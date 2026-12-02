import fs from "fs";
import path from "path";
import { createRequire } from "module";

const require = createRequire(import.meta.url);
const sharp = require("sharp");
const root = path.resolve(".");
const resultDir = path.join(root, ".tmp", "multiple-test", "student-results", "session-01");
const outDir = path.join(root, ".tmp", "journal-figures");
fs.mkdirSync(outDir, { recursive: true });

const c = { teal: "#287F8E", blue: "#2E5F8A", orange: "#B96937", grey: "#AEB8C2", dark: "#111827", grid: "#D9DDE2" };
const font = "Arial, 'Microsoft YaHei', sans-serif";

function csv(file) {
  const [head, ...rows] = fs.readFileSync(path.join(resultDir, file), "utf8").trim().split(/\r?\n/);
  const headers = head.split(",");
  return rows.map(row => Object.fromEntries(headers.map((h, i) => [h, row.split(",")[i]])));
}
function n(v) { return Number(v); }
function esc(v) { return String(v).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;"); }
function yMap(v, min, max, top, bottom) { return bottom - (v - min) / (max - min) * (bottom - top); }
function xMap(v, min, max, left, right) { return left + (v - min) / (max - min) * (right - left); }
function label(x, y, text, cls="small", anchor="start") { return `<text x="${x}" y="${y}" class="${cls}" text-anchor="${anchor}">${esc(text)}</text>`; }
function panel(x, y, text) { return `<rect x="${x}" y="${y}" width="35" height="33" fill="#000"/><text x="${x + 10}" y="${y + 24}" class="panel">${text}</text>`; }
function svg(body, width, height) {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}"><rect width="100%" height="100%" fill="white"/><style>text{font-family:${font};fill:${c.dark}}.title{font-size:27px;font-weight:700}.label{font-size:18px}.small{font-size:14px}.tiny{font-size:12px}.panel{font-size:20px;font-weight:700;fill:white}.axis{stroke:${c.dark};stroke-width:1.5}.grid{stroke:${c.grid};stroke-width:1}</style>${body}</svg>`;
}
async function exportPng(name, body, width, height) { await sharp(Buffer.from(svg(body, width, height))).png().toFile(path.join(outDir, name)); }
function logp(v) { return -Math.log10(Math.max(n(v), Number.MIN_VALUE)); }

function fig2(discovery, locked) {
  const width = 1600, height = 760;
  const a = { left: 120, right: 920, top: 110, bottom: 620 };
  const b = { left: 1080, right: 1510, top: 110, bottom: 620 };
  const vals = discovery.map(d => ({ x: n(d.delta_AML_minus_ALL), raw: n(d.raw), bh: n(d.bh), bonf: n(d.bonferroni), probe: d.probe }));
  const xs = vals.map(d => d.x), ys = vals.map(d => logp(d.raw));
  const xmin = Math.floor(Math.min(...xs) / 1000) * 1000, xmax = Math.ceil(Math.max(...xs) / 1000) * 1000;
  const ymax = Math.ceil(Math.max(...ys));
  const lockSet = new Set(locked.map(d => d.probe));
  let body = label(a.left, 52, "Discovery family: effect and significance", "title") + panel(46, 32, "A");
  for (let t = 0; t <= ymax; t += 2) { const y = yMap(t, 0, ymax, a.top, a.bottom); body += `<line x1="${a.left}" x2="${a.right}" y1="${y}" y2="${y}" class="grid"/>${label(a.left - 12, y + 5, t, "small", "end")}`; }
  for (let t = xmin; t <= xmax; t += 2000) { const x = xMap(t, xmin, xmax, a.left, a.right); body += `<line x1="${x}" x2="${x}" y1="${a.top}" y2="${a.bottom}" class="grid"/>${label(x, a.bottom + 28, t.toLocaleString(), "small", "middle")}`; }
  body += `<line x1="${a.left}" x2="${a.left}" y1="${a.top}" y2="${a.bottom}" class="axis"/><line x1="${a.left}" x2="${a.right}" y1="${a.bottom}" y2="${a.bottom}" class="axis"/>`;
  vals.forEach(d => { const col = lockSet.has(d.probe) ? c.orange : d.bonf <= .05 ? c.blue : d.bh <= .05 ? c.teal : c.grey; const r = lockSet.has(d.probe) ? 4.0 : d.bonf <= .05 ? 2.5 : 1.5; body += `<circle cx="${xMap(d.x,xmin,xmax,a.left,a.right)}" cy="${yMap(logp(d.raw),0,ymax,a.top,a.bottom)}" r="${r}" fill="${col}" opacity="${lockSet.has(d.probe) ? .98 : .62}"/>`; });
  const rawY = yMap(logp(.05),0,ymax,a.top,a.bottom); body += `<line x1="${a.left}" x2="${a.right}" y1="${rawY}" y2="${rawY}" stroke="${c.dark}" stroke-width="1.2" stroke-dasharray="6 5"/>`;
  body += label((a.left+a.right)/2,a.bottom+65,"AML - ALL mean difference","label","middle") + `<text x="25" y="${(a.top+a.bottom)/2}" class="label" transform="rotate(-90 25 ${(a.top+a.bottom)/2})" text-anchor="middle">-log10 raw p value</text>`;
  [[c.grey,"BH > 0.05",430],[c.teal,"BH <= 0.05",535],[c.blue,"Bonferroni <= 0.05",640],[c.orange,"10 locked candidates",790]].forEach(([color,name,x])=>{body += `<circle cx="${x}" cy="92" r="5" fill="${color}"/>${label(x+10,97,name,"tiny")}`;});
  const counts = [["Raw p", vals.filter(d=>d.raw<=.05).length,c.grey],["BH",vals.filter(d=>d.bh<=.05).length,c.teal],["Bonferroni",vals.filter(d=>d.bonf<=.05).length,c.blue]];
  body += label(b.left, 52, "Discovery counts by decision rule", "title") + panel(1007, 32, "B");
  const max = 1800; for(let t=0;t<=max;t+=300){const y=yMap(t,0,max,b.top,b.bottom); body+=`<line x1="${b.left}" x2="${b.right}" y1="${y}" y2="${y}" class="grid"/>${label(b.left-10,y+5,t,"small","end")}`;}
  body += `<line x1="${b.left}" x2="${b.left}" y1="${b.top}" y2="${b.bottom}" class="axis"/><line x1="${b.left}" x2="${b.right}" y1="${b.bottom}" y2="${b.bottom}" class="axis"/>`;
  counts.forEach(([name,value,color],i)=>{const x=b.left+55+i*135,w=80,y=yMap(value,0,max,b.top,b.bottom); body+=`<rect x="${x}" y="${y}" width="${w}" height="${b.bottom-y}" fill="${color}"/>${label(x+w/2,y-12,value.toLocaleString(),"label","middle")}${label(x+w/2,b.bottom+30,name,"small","middle")}`;});
  body += `<text x="1035" y="${(b.top+b.bottom)/2}" class="label" transform="rotate(-90 1035 ${(b.top+b.bottom)/2})" text-anchor="middle">Discoveries among 7,129 probes</text>`;
  return body;
}
function fig3(selection) {
  const width=1600,height=860, left=135,right=1510; const rows=[ ["Bonferroni adjusted p","bonferroni","WRONG_bonf_after_selecting_top20",140,390,"A"], ["BH adjusted p","bh","WRONG_bh_after_selecting_top20",515,765,"B"] ];
  let body=""; selection.sort((a,b)=>n(a.raw)-n(b.raw));
  rows.forEach(([title,full,post,top,bottom,letter])=>{body+=label(left,top-46,title,"title")+panel(50,top-63,letter); const all=selection.flatMap(d=>[logp(d[full]),logp(d[post])]);const max=Math.ceil(Math.max(...all)); for(let t=0;t<=max;t+=2){const y=yMap(t,0,max,top,bottom);body+=`<line x1="${left}" x2="${right}" y1="${y}" y2="${y}" class="grid"/>${label(left-10,y+5,t,"small","end")}`;}body+=`<line x1="${left}" x2="${left}" y1="${top}" y2="${bottom}" class="axis"/><line x1="${left}" x2="${right}" y1="${bottom}" y2="${bottom}" class="axis"/>`;
    selection.forEach((d,i)=>{const x=left+25+i*((right-left-50)/19), y1=yMap(logp(d[full]),0,max,top,bottom),y2=yMap(logp(d[post]),0,max,top,bottom);body+=`<line x1="${x}" x2="${x}" y1="${y1}" y2="${y2}" stroke="${c.grid}" stroke-width="2"/><circle cx="${x}" cy="${y1}" r="5" fill="${c.blue}"/><circle cx="${x}" cy="${y2}" r="5" fill="white" stroke="${c.orange}" stroke-width="2"/>`; if(letter==="B")body+=label(x,bottom+28,i+1,"tiny","middle");});
    body+=`<text x="45" y="${(top+bottom)/2}" class="label" transform="rotate(-90 45 ${(top+bottom)/2})" text-anchor="middle">-log10 adjusted p</text>`;
  });
  body += `<circle cx="1150" cy="108" r="5" fill="${c.blue}"/>${label(1162,113,"Full 7,129-probe family","small")}<circle cx="1380" cy="108" r="5" fill="white" stroke="${c.orange}" stroke-width="2"/>${label(1392,113,"Post hoc 20-probe family","small")}${label((left+right)/2,835,"Rank by raw p value among selected top 20 probes","label","middle")}`;
  return body;
}
function fig4(rep) {
  const width=1600,height=880, a={left:340,right:890,top:125,bottom:745}, b={left:1050,right:1510,top:125,bottom:745}; const d=rep.slice().sort((x,y)=>n(x.delta_AML_minus_ALL)-n(y.delta_AML_minus_ALL)); const all=[...d.map(x=>n(x.discovery_delta)),...d.map(x=>n(x.ci95_low)),...d.map(x=>n(x.ci95_high))], min=Math.floor(Math.min(...all)/1000)*1000,max=Math.ceil(Math.max(...all)/1000)*1000;
  let body=label(a.left,52,"Discovery set", "title")+panel(50,32,"A")+label(b.left,52,"Holdout set", "title")+panel(965,32,"B");
  [a,b].forEach((p,i)=>{for(let t=min;t<=max;t+=2000){const x=xMap(t,min,max,p.left,p.right);body+=`<line x1="${x}" x2="${x}" y1="${p.top}" y2="${p.bottom}" class="grid"/>${label(x,p.bottom+27,t.toLocaleString(),"small","middle")}`;}const zero=xMap(0,min,max,p.left,p.right);body+=`<line x1="${p.left}" x2="${p.right}" y1="${p.bottom}" y2="${p.bottom}" class="axis"/><line x1="${zero}" x2="${zero}" y1="${p.top}" y2="${p.bottom}" stroke="${c.dark}" stroke-width="1.1" stroke-dasharray="6 5"/>${label((p.left+p.right)/2,p.bottom+67,"AML - ALL mean difference","label","middle")}`;});
  d.forEach((row,i)=>{const y=a.top+22+i*64,col=row.replicated==="True"||row.replicated===true?c.blue:c.grey;body+=`${label(a.left-14,y+5,row.probe,"small","end")}<circle cx="${xMap(n(row.discovery_delta),min,max,a.left,a.right)}" cy="${y}" r="6" fill="${col}"/>`; const x1=xMap(n(row.ci95_low),min,max,b.left,b.right),x2=xMap(n(row.ci95_high),min,max,b.left,b.right),xp=xMap(n(row.delta_AML_minus_ALL),min,max,b.left,b.right);body+=`<line x1="${x1}" x2="${x2}" y1="${y}" y2="${y}" stroke="${col}" stroke-width="3"/><circle cx="${xp}" cy="${y}" r="6" fill="${col}"/>`;});
  body += `<circle cx="1240" cy="792" r="6" fill="${c.blue}"/>${label(1252,797,"Passes holdout criterion","small")}<circle cx="1430" cy="792" r="6" fill="${c.grey}"/>${label(1442,797,"Does not pass criterion","small")}`;
  return body;
}
const discovery=csv("discovery.csv"), selection=csv("selection-bias.csv"), locked=csv("locked-candidates.csv"), replication=csv("replication.csv");
await exportPng("figure-2-discovery-landscape.png",fig2(discovery,locked),1600,760);
await exportPng("figure-3-selection-bias.png",fig3(selection),1600,860);
await exportPng("figure-4-holdout-effects.png",fig4(replication),1600,880);
