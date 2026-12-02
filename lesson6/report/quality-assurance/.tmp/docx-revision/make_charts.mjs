import fs from "fs";
import path from "path";
import { createRequire } from "module";

const require = createRequire(import.meta.url);
const sharp = require("sharp");

const outDir = path.resolve(".tmp/docx-revision/charts");
fs.mkdirSync(outDir, { recursive: true });

const font = "Arial, Microsoft YaHei, sans-serif";
const colors = { raw: "#274C77", bonf: "#7B8794", bh: "#9B1B30", pass: "#274C77", fail: "#B8C1C9" };

async function writeSvg(name, body, width = 1600, height = 900) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">
    <rect width="100%" height="100%" fill="white"/>
    <style>text { font-family: ${font}; fill: #111827; } .axis { stroke: #1F2937; stroke-width: 2; } .grid { stroke: #D9DDE2; stroke-width: 1; } .small { font-size: 28px; } .label { font-size: 32px; } .title { font-size: 38px; font-weight: 700; }</style>
    ${body}
  </svg>`;
  await sharp(Buffer.from(svg)).png().toFile(path.join(outDir, name));
}

function barChartSimulation() {
  const data = [
    { label: "All null", raw: 49.944, bonf: 0.051, bh: 0.052 },
    { label: "Signal δ = 1.0", raw: 122.523, bonf: 6.001, bh: 30.094 },
    { label: "Signal δ = 0.5", raw: 72.361, bonf: 0.270, bh: 0.407 },
  ];
  const left = 170, top = 100, right = 1450, bottom = 700, max = 130;
  let body = `<text x="${left}" y="55" class="title">Mean discoveries across 1,000 simulations</text>`;
  for (let tick = 0; tick <= max; tick += 25) {
    const y = bottom - (tick / max) * (bottom - top);
    body += `<line x1="${left}" y1="${y}" x2="${right}" y2="${y}" class="grid"/><text x="${left - 20}" y="${y + 10}" class="small" text-anchor="end">${tick}</text>`;
  }
  body += `<line x1="${left}" y1="${top}" x2="${left}" y2="${bottom}" class="axis"/><line x1="${left}" y1="${bottom}" x2="${right}" y2="${bottom}" class="axis"/>`;
  const groupCenters = [400, 800, 1200];
  const series = [["raw", "Raw p"], ["bonf", "Bonferroni"], ["bh", "BH"]];
  data.forEach((group, i) => {
    const offsets = [-72, 0, 72];
    series.forEach(([key], j) => {
      const h = (group[key] / max) * (bottom - top);
      const x = groupCenters[i] + offsets[j] - 27;
      const y = bottom - h;
      const valueLabel = group[key] < 1 ? "" : `<text x="${x + 27}" y="${Math.max(y - 12, 85)}" class="small" text-anchor="middle">${group[key].toFixed(1)}</text>`;
      body += `<rect x="${x}" y="${y}" width="54" height="${h}" fill="${colors[key]}"/>${valueLabel}`;
    });
    body += `<text x="${groupCenters[i]}" y="${bottom + 52}" class="label" text-anchor="middle">${group.label}</text>`;
  });
  [["Raw p", colors.raw], ["Bonferroni", colors.bonf], ["BH", colors.bh]].forEach(([name, color], i) => {
    const x = 870 + i * 190;
    body += `<rect x="${x}" y="760" width="28" height="28" fill="${color}"/><text x="${x + 40}" y="783" class="small">${name}</text>`;
  });
  return body;
}

function barChartDiscovery() {
  const data = [["Raw p", 1694, colors.raw], ["BH", 535, colors.bh], ["Bonferroni", 26, colors.bonf]];
  const left = 240, top = 110, right = 1400, bottom = 700, max = 1800;
  let body = `<text x="${left}" y="55" class="title">Discoveries in the train set</text>`;
  for (let tick = 0; tick <= max; tick += 300) {
    const y = bottom - (tick / max) * (bottom - top);
    body += `<line x1="${left}" y1="${y}" x2="${right}" y2="${y}" class="grid"/><text x="${left - 20}" y="${y + 10}" class="small" text-anchor="end">${tick}</text>`;
  }
  body += `<line x1="${left}" y1="${top}" x2="${left}" y2="${bottom}" class="axis"/><line x1="${left}" y1="${bottom}" x2="${right}" y2="${bottom}" class="axis"/>`;
  data.forEach(([label, value, color], i) => {
    const x = 410 + i * 350;
    const h = (value / max) * (bottom - top);
    body += `<rect x="${x}" y="${bottom - h}" width="150" height="${h}" fill="${color}"/><text x="${x + 75}" y="${bottom - h - 16}" class="label" text-anchor="middle">${value}</text><text x="${x + 75}" y="${bottom + 52}" class="label" text-anchor="middle">${label}</text>`;
  });
  body += `<text x="${(left + right) / 2}" y="810" class="small" text-anchor="middle">All 7,129 probes were included in the pre-specified family</text>`;
  return body;
}

function replicationChart() {
  const rows = [
    ["U22376_cds2_s_at", 0.023186, true], ["X59417_at", 0.000154728, true], ["M55150_at", 0.00901694, true],
    ["M31211_s_at", 0.00010238, true], ["L13278_at", 0.107479, false], ["D26156_s_at", 0.0197458, true],
    ["M92287_at", 0.0000541245, true], ["U09087_s_at", 0.390191, false], ["U05259_rna1_at", 0.0000565933, true], ["X74262_at", 0.260377, false],
  ];
  const left = 400, top = 110, right = 1430, bottom = 770, max = 4.6;
  let body = `<text x="${left}" y="55" class="title">Holdout validation of pre-locked candidates</text>`;
  for (let tick = 0; tick <= 4; tick += 1) {
    const x = left + (tick / max) * (right - left);
    body += `<line x1="${x}" y1="${top}" x2="${x}" y2="${bottom}" class="grid"/><text x="${x}" y="${bottom + 45}" class="small" text-anchor="middle">${tick}</text>`;
  }
  const threshold = -Math.log10(0.05);
  const tx = left + (threshold / max) * (right - left);
  body += `<line x1="${tx}" y1="${top}" x2="${tx}" y2="${bottom}" stroke="#111827" stroke-width="3" stroke-dasharray="10,8"/><text x="${tx + 8}" y="${top + 30}" class="small">Bonferroni threshold</text>`;
  rows.forEach(([label, p, pass], i) => {
    const y = 130 + i * 62;
    const value = -Math.log10(p);
    const w = (value / max) * (right - left);
    body += `<text x="${left - 22}" y="${y + 23}" class="small" text-anchor="end">${label}</text><rect x="${left}" y="${y}" width="${w}" height="34" fill="${pass ? colors.pass : colors.fail}"/><text x="${Math.min(left + w + 12, right - 5)}" y="${y + 25}" class="small">${value.toFixed(2)}</text>`;
  });
  body += `<text x="${(left + right) / 2}" y="${bottom + 95}" class="small" text-anchor="middle">-log10 candidate-family Bonferroni adjusted p value; blue bars meet the pre-specified criterion</text>`;
  return body;
}

(async () => {
  await writeSvg("figure-1-simulation-discoveries.png", barChartSimulation());
  await writeSvg("figure-2-train-discoveries.png", barChartDiscovery());
  await writeSvg("figure-3-holdout-validation.png", replicationChart(), 1600, 950);
})();
