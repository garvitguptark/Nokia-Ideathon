// Builds the TunnelLifeline deck.
// Run: NODE_PATH=<dir with pptxgenjs, react, react-dom, react-icons, sharp> node deck/build.js <pptx skill>/scripts/apply_theme.js
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa6");
const { applyTheme } = require(process.argv[2]);

const OUT = path.join(__dirname, "..", "TunnelLifeline_TeamBackscatter.pptx");
const TEAM = "Team Backscatter";

// Dark "inside the tunnel" palette: rock, hi-vis orange, fibre-light cyan.
const THEME = {
  name: "TunnelLifeline",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "12171D", // slide background (rock dark)
    lt1: "FFFFFF", // main text
    dk2: "212932", // cards
    lt2: "B4BFCA", // secondary text
    accent1: "FF7A1A", // hi-vis orange
    accent2: "2CD3E1", // fibre light
    accent3: "7F8B98", // muted
    accent4: "FF5A5A", // alarm red
    accent5: "51CF66", // ok green
    accent6: "FFB020", // amber
    hlink: "2CD3E1", folHlink: "7F8B98",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "TunnelLifeline – Nokia Ideathon 2026";
pres.author = TEAM;
const C = pres.SchemeColor;
const WHITE = C.background1, SUB = C.background2, CARD = C.text2, BG = C.text1, ORANGE = C.accent1;

// ---------- helpers ----------
async function icon(name, hex) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + hex, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
async function circleIcon(slide, name, x, y, d, fill = ORANGE) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: `icon-bg-${name}` });
  const p = d * 0.25;
  slide.addImage({ data: await icon(name, "FFFFFF"), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: name.replace(/^Fa/, "") });
}
const body = (o) => Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: WHITE, valign: "top" }, o);
const card = (s, x, y, w, h, name, hl = false) =>
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: CARD }, line: hl ? { color: ORANGE, width: 1.5 } : { type: "none" }, objectName: name });

// ---------- tunnel cut-away illustration (SVG -> PNG) ----------
// Geometry in fractions of width/height, shared with label placement on the "How it works" slide.
const G = { portal: 0.14, boreTop: 0.46, floor: 0.8, end: 0.965, c0: 0.55, c1: 0.68, pipe: 0.75, fibre: 0.715, workers: [0.785, 0.845, 0.905] };
const HILL = [[0.14, 0.3], [0.2, 0.24], [0.3, 0.15], [0.42, 0.09], [0.55, 0.07], [0.68, 0.1], [0.8, 0.15], [0.9, 0.17], [1.0, 0.16]];

function rng(seed) {
  return () => { seed = (seed + 0x6d2b79f5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
}
function hillY(fx) {
  for (let i = 1; i < HILL.length; i++) if (fx <= HILL[i][0]) { const [x0, y0] = HILL[i - 1], [x1, y1] = HILL[i]; return y0 + ((fx - x0) / (x1 - x0)) * (y1 - y0); }
  return HILL[HILL.length - 1][1];
}

function tunnelSvg(W, H) {
  const X = (f) => (f * W).toFixed(1), Y = (f) => (f * H).toFixed(1), s = H / 450;
  const r = rng(7);
  const pts = HILL.map(([fx, fy]) => [fx * W, fy * H]);
  let hill = `M${pts[0][0]},${pts[0][1]}`;
  for (let i = 1; i < pts.length - 1; i++) hill += ` Q${pts[i][0]},${pts[i][1]} ${(pts[i][0] + pts[i + 1][0]) / 2},${(pts[i][1] + pts[i + 1][1]) / 2}`;
  hill += ` L${W},${pts[pts.length - 1][1]}`;
  const rock = `M${X(G.portal)},${Y(G.floor)} L${X(G.portal)},${Y(0.3)} ${hill.slice(hill.indexOf("Q") - 1)} L${W},${H} L0,${H} L0,${Y(G.floor)} Z`;

  const out = [];
  out.push(`<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
<defs>
 <linearGradient id="rock" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#323B46"/><stop offset="1" stop-color="#1A2028"/></linearGradient>
 <linearGradient id="bore" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#07090C"/><stop offset="1" stop-color="#141A21"/></linearGradient>
 <filter id="gS" filterUnits="userSpaceOnUse" x="0" y="0" width="${W}" height="${H}"><feGaussianBlur stdDeviation="${4 * s}"/></filter>
 <filter id="gL" filterUnits="userSpaceOnUse" x="0" y="0" width="${W}" height="${H}"><feGaussianBlur stdDeviation="${11 * s}"/></filter>
 <clipPath id="rockClip"><path d="${rock}"/></clipPath>
 <clipPath id="boreClip"><rect x="${X(G.portal)}" y="${Y(G.boreTop)}" width="${X(G.end - G.portal)}" height="${Y(G.floor - G.boreTop)}"/></clipPath>
</defs>`);
  // rock mass, rim light, strata
  out.push(`<path d="${rock}" fill="url(#rock)"/>`);
  out.push(`<path d="M${X(G.portal)},${Y(0.3)} ${hill.slice(hill.indexOf("Q") - 1)}" fill="none" stroke="#4A5562" stroke-width="${2 * s}"/>`);
  for (let k = 1; k <= 4; k++) {
    let d = "";
    for (let fx = 0; fx <= 1.001; fx += 0.02) d += `${d ? " L" : "M"}${X(fx)},${((Math.max(hillY(fx), 0.3 * (fx < G.portal)) + k * 0.15 + 0.03 * Math.sin(fx * 9 + k)) * H).toFixed(1)}`;
    out.push(`<path d="${d}" fill="none" stroke="#0E1318" stroke-opacity="0.55" stroke-width="${2.5 * s}" clip-path="url(#rockClip)"/>`);
  }
  // speckles in the rock
  for (let i = 0; i < 260; i++) {
    const fx = r(), fy = r(), x = fx * W, y = fy * H, rad = (3 + r() * 6) * s;
    const inBore = fx > G.portal - 0.01 && fx < G.end + 0.01 && fy > G.boreTop - 0.03 && fy < G.floor + 0.02;
    const inCavity = fx > G.c0 - 0.01 && fx < G.c1 + 0.01 && fy > 0.28;
    if (fy < hillY(fx) + 0.03 || inBore || inCavity || (fx < G.portal && fy < G.floor + 0.03)) continue;
    const n = 4 + Math.floor(r() * 3);
    const poly = Array.from({ length: n }, (_, j) => { const a = (j / n) * Math.PI * 2 + r() * 0.5, rr = rad * (0.6 + r() * 0.5); return `${(x + Math.cos(a) * rr).toFixed(1)},${(y + Math.sin(a) * rr).toFixed(1)}`; }).join(" ");
    out.push(`<polygon points="${poly}" fill="${r() > 0.5 ? "#3B4552" : "#161C23"}" fill-opacity="${(0.5 + r() * 0.4).toFixed(2)}"/>`);
  }
  // tunnel bore + ceiling lights (lights die at the collapse)
  out.push(`<rect x="${X(G.portal)}" y="${Y(G.boreTop)}" width="${X(G.end - G.portal)}" height="${Y(G.floor - G.boreTop)}" rx="${12 * s}" fill="url(#bore)"/>`);
  out.push(`<line x1="${X(G.portal)}" y1="${Y(G.floor)}" x2="${X(G.end)}" y2="${Y(G.floor)}" stroke="#3A4450" stroke-width="${3 * s}"/>`);
  for (let fx = G.portal + 0.035; fx < G.c0 - 0.02; fx += 0.055) {
    out.push(`<circle cx="${X(fx)}" cy="${Y(G.boreTop + 0.035)}" r="${26 * s}" fill="#FFC977" fill-opacity="0.35" filter="url(#gL)"/>`);
    out.push(`<circle cx="${X(fx)}" cy="${Y(G.boreTop + 0.035)}" r="${4.5 * s}" fill="#FFE9C2"/>`);
  }
  // collapse cavity, rubble
  const cav = [[G.c0, G.boreTop + 0.01], [G.c0 + 0.012, 0.4], [G.c0 + 0.035, 0.34], [G.c0 + 0.065, 0.31], [G.c0 + 0.095, 0.325], [G.c1 - 0.012, 0.37], [G.c1, G.boreTop + 0.01]];
  out.push(`<polygon points="${cav.map(([a, b]) => `${X(a)},${Y(b)}`).join(" ")}" fill="#07090C"/>`);
  const mid = (G.c0 + G.c1) / 2, half = (G.c1 - G.c0) / 2 + 0.03;
  const mound = (fx) => G.floor - (G.floor - 0.37) * Math.max(0, 1 - ((fx - mid) / half) ** 2);
  const rocks = [];
  for (let i = 0; i < 90; i++) {
    const fx = mid + (r() * 2 - 1) * half, top = mound(fx);
    if (top >= G.floor - 0.01) continue;
    const fy = top + r() * (G.floor - top), rad = (10 + r() * 16) * s, n = 5 + Math.floor(r() * 2);
    const x = fx * W, y = Math.min(fy * H, G.floor * H - rad * 0.4);
    const poly = Array.from({ length: n }, (_, j) => { const a = (j / n) * Math.PI * 2 + r() * 0.6, rr = rad * (0.65 + r() * 0.45); return `${(x + Math.cos(a) * rr).toFixed(1)},${(y + Math.sin(a) * rr).toFixed(1)}`; }).join(" ");
    rocks.push([y, `<polygon points="${poly}" fill="${["#3E4753", "#4B5562", "#323A45", "#56606C"][Math.floor(r() * 4)]}" stroke="#12171D" stroke-width="${1.5 * s}"/>`]);
  }
  rocks.sort((a, b) => a[0] - b[0]).forEach((p) => out.push(p[1]));
  // cracks above the collapse (what the fibre "hears" before it falls)
  const crack = (x0, pts) => { let x = x0, d = `M${X(x)},${Y(0.315)}`; for (const [dx, y] of pts) { x += dx; d += ` L${X(x)},${Y(y)}`; } return d; };
  for (const d of [crack(G.c0 + 0.05, [[-0.008, 0.28], [0.006, 0.25], [-0.01, 0.21], [0.004, 0.18]]), crack(G.c0 + 0.075, [[0.01, 0.285], [0.004, 0.25], [0.014, 0.22]]), crack(G.c0 + 0.03, [[-0.012, 0.3], [-0.01, 0.27]])]) {
    out.push(`<path d="${d}" fill="none" stroke="#FF7A1A" stroke-width="${8 * s}" stroke-opacity="0.45" filter="url(#gS)"/>`);
    out.push(`<path d="${d}" fill="none" stroke="#FF9A4A" stroke-width="${2.5 * s}" stroke-linejoin="round"/>`);
  }
  // utility pipe (survives through the rubble)
  out.push(`<line x1="${X(G.portal)}" y1="${Y(G.pipe)}" x2="${X(G.end - 0.008)}" y2="${Y(G.pipe)}" stroke="#6B7682" stroke-width="${7 * s}" stroke-linecap="round"/>`);
  // workers beyond the collapse, headlamps facing the rubble, first one knocking on the pipe
  G.workers.forEach((fx, i) => {
    const x = fx * W, bh = 0.16 * H, bw = 0.06 * H, base = G.floor * H, hy = base - bh - 0.045 * H;
    out.push(`<polygon points="${x - 0.04 * H},${hy - 0.015 * H} ${x - 0.26 * H},${hy - 0.07 * H} ${x - 0.26 * H},${hy + 0.09 * H}" fill="#FFF3BF" fill-opacity="0.10"/>`);
    out.push(`<rect x="${x - bw / 2}" y="${base - bh}" width="${bw}" height="${bh}" rx="${bw / 3}" fill="#6B7682"/>`);
    if (i === 0) out.push(`<line x1="${x}" y1="${base - bh + 0.035 * H}" x2="${x - 0.075 * H}" y2="${Y(G.pipe - 0.012)}" stroke="#6B7682" stroke-width="${bw / 2.6}" stroke-linecap="round"/>`);
    out.push(`<circle cx="${x}" cy="${hy}" r="${0.04 * H}" fill="#8A96A3"/>`);
    out.push(`<path d="M${x - 0.05 * H},${hy - 0.004 * H} A${0.05 * H},${0.05 * H} 0 0 1 ${x + 0.05 * H},${hy - 0.004 * H} Z" fill="#FF7A1A"/>`);
    out.push(`<circle cx="${x - 0.045 * H}" cy="${hy - 0.016 * H}" r="${14 * s}" fill="#FFF3BF" fill-opacity="0.6" filter="url(#gS)"/>`);
    out.push(`<circle cx="${x - 0.045 * H}" cy="${hy - 0.016 * H}" r="${3.5 * s}" fill="#FFFBEA"/>`);
  });
  // knock rings around the pipe
  const kx = G.workers[0] * W - 0.075 * H, ky = G.pipe * H;
  [[0.06, 0.9], [0.11, 0.55], [0.16, 0.28]].forEach(([rr, op]) =>
    out.push(`<circle cx="${kx}" cy="${ky}" r="${rr * H}" fill="none" stroke="#2CD3E1" stroke-opacity="${op}" stroke-width="${3 * s}" clip-path="url(#boreClip)"/>`));
  // fibre: glow + core, light pulses
  const fibre = `M${X(0.115)},${Y(0.66)} C${X(0.13)},${Y(0.66)} ${X(0.125)},${Y(G.fibre)} ${X(G.portal)},${Y(G.fibre)} L${X(G.end - 0.01)},${Y(G.fibre)}`;
  out.push(`<path d="${fibre}" fill="none" stroke="#2CD3E1" stroke-width="${12 * s}" stroke-opacity="0.55" filter="url(#gS)"/>`);
  out.push(`<path d="${fibre}" fill="none" stroke="#B5F6FB" stroke-width="${2.8 * s}"/>`);
  for (const fx of [0.26, 0.41]) {
    out.push(`<circle cx="${X(fx)}" cy="${Y(G.fibre)}" r="${22 * s}" fill="#2CD3E1" fill-opacity="0.8" filter="url(#gL)"/>`);
    out.push(`<circle cx="${X(fx)}" cy="${Y(G.fibre)}" r="${6 * s}" fill="#FFFFFF"/>`);
  }
  // portal frame, outside ground, DAS box with a waveform screen
  out.push(`<rect x="${X(G.portal - 0.006)}" y="${Y(G.boreTop - 0.06)}" width="${X(0.012)}" height="${Y(G.floor - G.boreTop + 0.06)}" fill="#5B6672"/>`);
  out.push(`<line x1="0" y1="${Y(G.floor)}" x2="${X(G.portal)}" y2="${Y(G.floor)}" stroke="#4A5562" stroke-width="${3 * s}"/>`);
  const bx = 0.025 * W, by = 0.56 * H, bw2 = 0.09 * W, bh2 = (G.floor - 0.56) * H;
  out.push(`<rect x="${bx}" y="${by}" width="${bw2}" height="${bh2}" rx="${8 * s}" fill="#FF7A1A"/>`);
  const sx = bx + 0.1 * bw2, sy = by + 0.18 * bh2, sw = 0.8 * bw2, sh = 0.45 * bh2;
  out.push(`<rect x="${sx}" y="${sy}" width="${sw}" height="${sh}" rx="${4 * s}" fill="#12171D"/>`);
  let wave = "";
  for (let i = 0; i <= 24; i++) wave += `${i ? " L" : "M"}${(sx + 0.06 * sw + (i / 24) * 0.88 * sw).toFixed(1)},${(sy + sh / 2 + Math.sin(i * 1.3) * sh * 0.3 * (i > 14 && i < 20 ? 1 : 0.25)).toFixed(1)}`;
  out.push(`<path d="${wave}" fill="none" stroke="#2CD3E1" stroke-width="${2.2 * s}"/>`);
  out.push(`</svg>`);
  return out.join("\n");
}
async function tunnelImg(W, H) {
  const png = await sharp(Buffer.from(tunnelSvg(W, H)), { density: 144 }).png().toBuffer();
  return "image/png;base64," + png.toString("base64");
}

// ---------- layouts ----------
pres.defineSlideMaster({
  title: "HERO",
  background: { color: BG },
  objects: [
    { placeholder: { options: { name: "kicker", type: "body", x: 0.5, y: 0.45, w: 6, h: 0.3, fontSize: 12, bold: true, color: ORANGE, charSpacing: 2, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.75, w: 9, h: 0.9, fontSize: 54, bold: true, color: WHITE, margin: 0, valign: "middle", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: BG },
  objects: [
    { placeholder: { options: { name: "kicker", type: "body", x: 0.5, y: 0.32, w: 9, h: 0.28, fontSize: 12, bold: true, color: ORANGE, charSpacing: 2, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.6, w: 9, h: 0.65, fontSize: 30, bold: true, color: WHITE, margin: 0, valign: "middle", align: "left" }, text: "" } },
    { text: { text: `TunnelLifeline  ·  ${TEAM}  ·  Nokia Ideathon 2026`, options: { x: 0.5, y: 5.22, w: 6, h: 0.25, fontSize: 10, color: C.accent3, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.22, w: 0.5, h: 0.25, fontSize: 10, color: C.accent3, align: "right" },
});
const content = (section, kicker, title) => {
  const sl = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  sl.addText(kicker, { placeholder: "kicker" });
  sl.addText(title, { placeholder: "title" });
  return sl;
};

(async () => {
  // ---------- 1. Title ----------
  pres.addSection({ title: "Idea" });
  let s = pres.addSlide({ masterName: "HERO", sectionTitle: "Idea" });
  s.addText("NOKIA IDEATHON 2026  ·  FIBRE SENSING + AI", { placeholder: "kicker" });
  s.addText("TunnelLifeline", { placeholder: "title" });
  s.addText("Every tunnel already runs a fibre cable. We turn it into a sensor that warns, locates, and lets trapped workers talk.", body({ x: 0.5, y: 1.72, w: 6.0, h: 0.75, fontSize: 16, color: SUB }));
  s.addText([
    { text: TEAM, options: { bold: true, color: WHITE, breakLine: true } },
    { text: "SRM IST, Kattankulathur", options: { color: SUB } },
  ], body({ x: 6.8, y: 0.45, w: 2.7, h: 0.55, fontSize: 12, align: "right" }));
  s.addImage({ data: await tunnelImg(2000, 605), x: 0, y: 2.6, w: 10, h: 3.025, altText: "Tunnel cut-away: a glowing fibre runs from a sensing box at the portal, through a collapse, to trapped workers knocking on a pipe" });
  s.addNotes("Open with the hook: every tunnel under construction already runs a fibre cable. We turn that cable into a sensor that warns, locates and listens.");

  // ---------- 2. Problem ----------
  s = content("Idea", "THE PROBLEM", "Collapses leave rescuers blind");
  const stats = [
    [[{ text: "41", options: { fontSize: 60 } }], "workers trapped · Silkyara, Uttarakhand (2023)"],
    [[{ text: "17", options: { fontSize: 60 } }, { text: " days", options: { fontSize: 24 } }], "before all 41 were brought out"],
    [[{ text: "8", options: { fontSize: 60 } }], "workers trapped · SLBC tunnel, Telangana (2025)"],
  ];
  const pains = [
    ["FaTriangleExclamation", "No warning", "The roof gives way without an alarm."],
    ["FaEyeSlash", "No location", "Nobody knows where it fell, or who is behind it."],
    ["FaVolumeXmark", "No voice", "Radios die in rock. Silkyara relied on one 4-inch pipe."],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    s.addText(stats[i][0], body({ x, y: 1.35, w: 2.8, h: 0.95, bold: true, color: ORANGE, fontFace: THEME.headFontFace, valign: "bottom" }));
    s.addText(stats[i][1], body({ x, y: 2.35, w: 2.7, h: 0.55, color: SUB }));
    card(s, x, 3.15, 2.8, 1.75, `pain-${i}`);
    await circleIcon(s, pains[i][0], x + 0.25, 3.35, 0.55, C.accent4);
    s.addText(pains[i][1], body({ x: x + 0.95, y: 3.35, w: 1.75, h: 0.55, fontSize: 18, bold: true, valign: "middle" }));
    s.addText(pains[i][2], body({ x: x + 0.25, y: 4.05, w: 2.35, h: 0.7, color: SUB }));
  }
  s.addNotes("Two collapses in two years. India is building more road, rail, metro and hydro tunnels than ever, and the same three gaps show up every time: no warning, no location, no communication.");

  // ---------- 3. Solution ----------
  pres.addSection({ title: "Solution" });
  s = content("Solution", "THE IDEA", "One fibre, three jobs");
  const jobs = [
    ["BEFORE", "FaBell", "Warn", "Hears micro-cracking in the rock. A rising crack rate triggers evacuation."],
    ["DURING", "FaLocationDot", "Locate", "Pinpoints the collapse to about 10 m within seconds."],
    ["AFTER", "FaEarListen", "Listen", "Trapped workers knock a code on pipe or rock. AI reads “4 alive, need water”."],
  ];
  for (let i = 0; i < 3; i++) {
    const [when, ic, head, desc] = jobs[i], x = 0.5 + i * 3.1;
    card(s, x, 1.45, 2.8, 2.95, `job-${head}`, i === 2);
    s.addText(when, body({ x: x + 0.25, y: 1.65, w: 2.3, h: 0.3, fontSize: 12, bold: true, color: ORANGE, charSpacing: 2 }));
    await circleIcon(s, ic, x + 0.25, 2.02, 0.7);
    s.addText(head, body({ x: x + 0.25, y: 2.9, w: 2.3, h: 0.45, fontSize: 22, bold: true, fontFace: THEME.headFontFace }));
    s.addText(desc, body({ x: x + 0.25, y: 3.38, w: 2.35, h: 0.95, color: SUB }));
    if (i < 2) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.84, y: 2.25, w: 0.22, h: 0.22, fill: { color: C.accent3 }, line: { type: "none" } });
  }
  s.addText("No powered devices inside the tunnel: only the fibre already laid for communications.", body({ x: 0.5, y: 4.6, w: 9, h: 0.4, fontSize: 16, italic: true, color: SUB, valign: "middle" }));
  s.addNotes("The key idea: one passive fibre cable does three jobs across the whole life of the tunnel. The third job, letting survivors talk, is what nobody else does.");

  // ---------- 4. How it works ----------
  s = content("Solution", "HOW IT WORKS", "The cable becomes a microphone");
  const IX = 0.5, IY = 1.35, IW = 9, IH = 2.25;
  s.addImage({ data: await tunnelImg(1800, 450), x: IX, y: IY, w: IW, h: IH, altText: "Tunnel cut-away showing the sensing box, glowing fibre on the utility pipe, the collapse, and workers knocking beyond it" });
  const ly = IY + (G.floor + 0.06) * IH;
  const lab = (fx, w, t, color = SUB, bold = false) => s.addText(t, body({ x: IX + fx * IW - w / 2, y: ly, w, h: 0.25, fontSize: 11, color, bold, align: "center" }));
  lab(0.07, 1.25, "DAS box + edge AI");
  lab(0.33, 2.4, "Glowing fibre on the utility pipe", C.accent2);
  lab((G.c0 + G.c1) / 2, 2.0, "Collapse found to ~10 m", ORANGE, true);
  lab(0.845, 1.6, "Crew knocks a code");
  const steps = [
    "Laser pulses run down the fibre; every metre reflects a little light back.",
    "A crack, collapse or knock shakes the fibre and changes that echo at an exact distance.",
    "Edge AI names the event and where it is, then alerts the site office and rescuers.",
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    s.addShape(pres.shapes.OVAL, { x, y: 3.9, w: 0.42, h: 0.42, fill: { color: ORANGE }, line: { type: "none" } });
    s.addText(String(i + 1), body({ x, y: 3.9, w: 0.42, h: 0.42, fontSize: 16, bold: true, align: "center", valign: "middle" }));
    s.addText(steps[i], body({ x: x + 0.57, y: 3.88, w: 2.35, h: 1.1 }));
  }
  s.addNotes("This is Distributed Acoustic Sensing (DAS). The interrogator fires laser pulses into an ordinary telecom fibre and reads the Rayleigh backscatter. Any vibration changes the backscatter at that exact distance, so the whole cable becomes thousands of microphones, every few metres.");

  // ---------- 5. Built to survive ----------
  s = content("Solution", "ROBUSTNESS", "Built to survive the collapse");
  const surv = [
    ["FaPlug", "Brains stay outside", "The interrogator sits at the portal, never under the rubble."],
    ["FaLink", "Fibre rides on the pipe", "At Silkyara the pipe survived. Knocks on steel carry far."],
    ["FaBolt", "Even a cut fibre helps", "The break point itself marks the collapse face."],
    ["FaWaveSquare", "The intact fibre keeps listening", "Knocks travel through rock and pipe to the fibre at the debris."],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.45 + i * 0.88;
    await circleIcon(s, surv[i][0], 0.5, y + 0.08, 0.58);
    s.addText([
      { text: surv[i][1], options: { bold: true, fontSize: 16, breakLine: true } },
      { text: surv[i][2], options: { fontSize: 14, color: SUB } },
    ], body({ x: 1.3, y, w: 4.6, h: 0.75, valign: "middle" }));
  }
  card(s, 6.3, 1.45, 3.2, 3.45, "quote-card", true);
  s.addText([
    { text: "A rescue team's first two questions:", options: { fontSize: 14, color: SUB, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Where is it, and is anyone alive?", options: { fontSize: 24, bold: true, fontFace: THEME.headFontFace, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "TunnelLifeline answers both within seconds.", options: { fontSize: 16, bold: true, color: ORANGE } },
  ], body({ x: 6.6, y: 1.65, w: 2.65, h: 3.05, valign: "middle" }));
  s.addNotes("Judges will ask: won't the collapse destroy the sensor? Answer: the electronics are outside; the fibre is armoured and clamped to the utility pipe, which is what survived at Silkyara; and even when the fibre breaks, the break tells us exactly where the collapse face is, while the intact fibre up to the debris still hears knocks carried through the pipe and rock.");

  // ---------- 6. Tap code ----------
  s = content("Solution", "SURVIVOR COMMS", "Talking through the rock");
  card(s, 0.5, 1.45, 4.7, 3.45, "tap-card", true);
  s.addText("KNOCK CODE  ·  on pipe or rock", body({ x: 0.75, y: 1.62, w: 4.3, h: 0.3, fontSize: 12, bold: true, color: ORANGE, charSpacing: 1 }));
  const codes = [[[4], "Number of knocks = people alive"], [[3, 3, 3], "Injured: need medical help"], [[2, 2], "Need air or water"], [[5], "We hear you (fast knocks)"]];
  for (let r = 0; r < 4; r++) {
    const y = 2.08 + r * 0.68;
    let dx = 0.75;
    for (const g of codes[r][0]) {
      for (let k = 0; k < g; k++) { s.addShape(pres.shapes.OVAL, { x: dx, y: y + 0.15, w: 0.15, h: 0.15, fill: { color: r === 0 ? C.accent2 : ORANGE }, line: { type: "none" } }); dx += 0.17; }
      dx += 0.1;
    }
    s.addText(codes[r][1], body({ x: 2.75, y, w: 2.3, h: 0.45, valign: "middle", bold: r === 0 }));
  }
  s.addText("What the AI does", body({ x: 5.6, y: 1.45, w: 3.9, h: 0.4, fontSize: 18, bold: true, fontFace: THEME.headFontFace }));
  s.addText([
    { text: "Separates human knocks from drilling, blasting and rockfall", options: { bullet: true, breakLine: true } },
    { text: "Groups knocks by rhythm to read the code", options: { bullet: true, breakLine: true } },
    { text: "Confirms only when the message repeats, so no false hope", options: { bullet: true, breakLine: true } },
    { text: "Rescuers reply by hammering on the pipe", options: { bullet: true } },
  ], body({ x: 5.6, y: 1.95, w: 3.9, h: 2.1, paraSpaceAfter: 6 }));
  s.addText("The card goes up at every work face and into safety induction, like a fire drill.", body({ x: 5.6, y: 4.2, w: 3.9, h: 0.7, italic: true, color: SUB }));
  s.addNotes("Low-tech on the worker side, high-tech on the rescue side. Workers need no device and no battery: a stone or spanner on the pipe is enough.");

  // ---------- 7. AI pipeline ----------
  s = content("Solution", "THE AI", "From vibration to decision");
  const flow = [["Raw fibre signal", "vibration vs distance"], ["Spectrogram", "time × frequency"], ["Lightweight CNN", "on the edge box"], ["Event + location", "what, where, how sure"]];
  for (let i = 0; i < 4; i++) {
    const x = 0.5 + i * 2.35, last = i === 3;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.45, w: 1.95, h: 0.95, rectRadius: 0.08, fill: { color: last ? ORANGE : CARD }, line: { type: "none" }, objectName: `flow-${i}` });
    s.addText([
      { text: flow[i][0], options: { bold: true, fontSize: 14, breakLine: true } },
      { text: flow[i][1], options: { fontSize: 12, color: last ? WHITE : SUB } },
    ], body({ x: x + 0.1, y: 1.45, w: 1.75, h: 0.95, align: "center", valign: "middle" }));
    if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.02, y: 1.8, w: 0.26, h: 0.24, fill: { color: C.accent3 }, line: { type: "none" } });
  }
  const outs = [
    ["WARN", C.accent6, "Crack rate rising", "Amber, then red: evacuate before the roof goes."],
    ["LOCATE", C.accent4, "Sudden burst or signal break", "“Collapse at 412 m from the portal.”"],
    ["DECODE", C.accent2, "Knock sequence", "“3 alive · need medical help”"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    card(s, x, 2.7, 2.8, 1.5, `out-${outs[i][0]}`);
    s.addText([
      { text: outs[i][0], options: { bold: true, fontSize: 16, color: outs[i][1], charSpacing: 2, breakLine: true } },
      { text: outs[i][2], options: { bold: true, fontSize: 14, breakLine: true } },
      { text: outs[i][3], options: { fontSize: 14, color: SUB } },
    ], body({ x: x + 0.22, y: 2.8, w: 2.45, h: 1.3, valign: "middle" }));
  }
  s.addText([
    { text: "Event classes: ", options: { bold: true } },
    { text: "rock crack · machinery · blasting · vehicle · footsteps · human knock", options: { color: SUB, breakLine: true } },
    { text: "Runs offline at the portal, so it keeps working even if the network is down.", options: { color: SUB } },
  ], body({ x: 0.5, y: 4.4, w: 9, h: 0.6 }));
  s.addNotes("The model is small enough for a Raspberry Pi or Jetson. Training data: public DAS datasets plus our own lab recordings, with synthetic knock patterns mixed into real machinery noise.");

  // ---------- 8. Novelty ----------
  pres.addSection({ title: "Case" });
  s = content("Case", "NOVELTY", "Why this is new");
  const mark = (c) => ({ "✓": { color: C.accent5, bold: true }, "✗": { color: C.accent3 }, None: { color: ORANGE, bold: true } }[c] || { color: SUB });
  const hdr = (t, hl) => ({ text: t, options: { bold: true, color: WHITE, fill: { color: hl ? ORANGE : CARD }, align: "center" } });
  const rows = [
    ["Early warning", "Partly", "✗", "✗", "✓"],
    ["Locates the collapse", "Partly", "✗", "Partly", "✓"],
    ["Talks to survivors", "Partly", "Partly", "✗", "✓"],
    ["Survives the collapse", "✗", "✗", "✗", "✓"],
    ["Powered devices inside", "Many", "Many", "Many", "None"],
  ];
  const tbl = [[{ text: "", options: { fill: { color: CARD } } }, hdr("Geophones"), hdr("Radio"), hdr("CCTV"), hdr("TunnelLifeline", true)]];
  rows.forEach((row, i) => tbl.push(row.map((c, j) => ({
    text: c,
    options: Object.assign({ align: j === 0 ? "left" : "center", fill: { color: i % 2 ? CARD : BG } }, j === 0 ? { bold: true, color: WHITE } : mark(c)),
  }))));
  s.addTable(tbl, { x: 0.5, y: 1.45, w: 9, colW: [2.6, 1.55, 1.55, 1.55, 1.75], rowH: 0.38, fontSize: 14, fontFace: THEME.bodyFontFace, border: { type: "none" }, valign: "middle", margin: [0, 0.12, 0, 0.12] });
  card(s, 0.5, 3.95, 4.4, 0.95, "exists");
  s.addText([
    { text: "Already exists: ", options: { bold: true } },
    { text: "fibre sensing for mine micro-seismics, knock-based miner location (research), Indian Railways' Gajraj for elephants.", options: { color: SUB } },
  ], body({ x: 0.7, y: 3.95, w: 4.05, h: 0.95, valign: "middle" }));
  card(s, 5.1, 3.95, 4.4, 0.95, "new", true);
  s.addText([
    { text: "What's new: ", options: { bold: true, color: ORANGE } },
    { text: "one fibre that warns, locates and listens, a simple knock code, and a pipe-coupled design built to survive." },
  ], body({ x: 5.3, y: 3.95, w: 4.05, h: 0.95, valign: "middle" }));
  s.addNotes("Be upfront about prior art: it makes the novelty claim credible. Individual pieces exist; nobody combines collapse warning, collapse location and survivor communication on a single passive fibre.");

  // ---------- 9. Prototype ----------
  s = content("Case", "PROOF OF CONCEPT", "Prototype plan (Jan 2027)");
  card(s, 0.5, 1.45, 4.3, 3.45, "rig");
  await circleIcon(s, "FaMicrochip", 0.75, 1.65, 0.5);
  s.addText("Lab rig", body({ x: 1.4, y: 1.65, w: 3, h: 0.5, fontSize: 18, bold: true, valign: "middle", fontFace: THEME.headFontFace }));
  s.addText([
    { text: "Fibre-coupled 1550 nm laser", options: { bullet: true, breakLine: true } },
    { text: "1 km fibre spool + couplers (dual Mach-Zehnder, for location)", options: { bullet: true, breakLine: true } },
    { text: "Photodetector + fast ADC", options: { bullet: true, breakLine: true } },
    { text: "Raspberry Pi 5 running the AI", options: { bullet: true, breakLine: true } },
    { text: "Steel pipe + rock-block test rig", options: { bullet: true } },
  ], body({ x: 0.75, y: 2.25, w: 3.85, h: 1.8, paraSpaceAfter: 3 }));
  s.addText([
    { text: "≈ ₹20–25k estimated", options: { bold: true, color: ORANGE, fontSize: 16, breakLine: true } },
    { text: "At scale: a commercial φ-OTDR DAS box", options: { fontSize: 12, color: SUB } },
  ], body({ x: 0.75, y: 4.15, w: 3.85, h: 0.65 }));
  const weeks = [
    ["Build", "Fibre on a steel pipe and rock blocks; first knock signals"],
    ["Record", "Dataset of knocks, drilling, hammering, footsteps"],
    ["Train", "CNN + knock decoder; tune out false alarms"],
    ["Demo", "Knock a code → dashboard: “3 alive · medical · 230 m”"],
  ];
  s.addShape(pres.shapes.LINE, { x: 5.42, y: 1.7, w: 0, h: 2.65, line: { color: C.accent3, width: 1.5 } });
  for (let i = 0; i < 4; i++) {
    const y = 1.45 + i * 0.88;
    s.addShape(pres.shapes.OVAL, { x: 5.3, y: y + 0.13, w: 0.24, h: 0.24, fill: { color: ORANGE }, line: { type: "none" } });
    s.addText([
      { text: `WEEK ${i + 1}  ·  ${weeks[i][0].toUpperCase()}`, options: { bold: true, fontSize: 12, color: ORANGE, charSpacing: 1, breakLine: true } },
      { text: weeks[i][1], options: { fontSize: 14 } },
    ], body({ x: 5.75, y, w: 3.75, h: 0.8 }));
  }
  s.addNotes("Everything on the lab rig is off-the-shelf. A Mach-Zehnder interferometer detects vibration; using two (dual Mach-Zehnder) lets us estimate where along the fibre the knock happened. In a real tunnel this is replaced by a commercial phase-OTDR DAS interrogator.");

  // ---------- 10. Impact ----------
  s = content("Case", "IMPACT", "Where it goes next");
  const where = [["FaRoad", "Road tunnels"], ["FaTrain", "Rail tunnels"], ["FaTrainSubway", "Metro tunnels"], ["FaWater", "Hydro & irrigation"], ["FaMountain", "Mines"], ["FaPersonDigging", "Utility tunnels"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.5 + (i % 2) * 2.2, y = 1.5 + Math.floor(i / 2) * 1.15;
    await circleIcon(s, where[i][0], x, y, 0.6);
    s.addText(where[i][1], body({ x: x + 0.72, y, w: 1.4, h: 0.6, valign: "middle" }));
  }
  const big = [["~40 km", "of fibre per interrogator (Indian Railways DAS spec)"], ["1 cable", "for warning, location and rescue comms"]];
  for (let i = 0; i < 2; i++) {
    const x = 5.1 + i * 2.25;
    s.addText(big[i][0], body({ x, y: 1.4, w: 2.1, h: 0.6, fontSize: 32, bold: true, color: ORANGE, fontFace: THEME.headFontFace }));
    s.addText(big[i][1], body({ x, y: 2.0, w: 2.05, h: 0.55, fontSize: 12, color: SUB }));
  }
  card(s, 5.1, 2.75, 4.4, 2.15, "beyond", true);
  s.addText([
    { text: "Same box, more uses", options: { bold: true, fontSize: 16, color: ORANGE, breakLine: true } },
    { text: "After construction, it stays on as permanent tunnel health monitoring.", options: { bullet: true, breakLine: true } },
    { text: "On telecom routes it becomes FiberGuard: catching digging before a fibre cut, for Nokia's operator customers.", options: { bullet: true } },
  ], body({ x: 5.35, y: 2.9, w: 4.0, h: 1.9, paraSpaceAfter: 6, valign: "middle" }));
  s.addNotes("The 40 km figure comes from RDSO's specification for Indian Railways' DAS intrusion detection, which asks for at least 40 km of optical distance per channel. The same platform extends to telecom fibre protection, which is Nokia's core market.");

  // ---------- 11. Team ----------
  pres.addSection({ title: "Team" });
  s = pres.addSlide({ masterName: "HERO", sectionTitle: "Team" });
  s.addText("THANK YOU", { placeholder: "kicker" });
  s.addText(TEAM, { placeholder: "title" });
  s.addText("SRM Institute of Science and Technology, Kattankulathur  ·  Department of ECE", body({ x: 0.5, y: 1.68, w: 6.5, h: 0.3, color: SUB }));
  s.addText("garvit.gupta.rk@gmail.com", body({ x: 6.8, y: 0.45, w: 2.7, h: 0.3, fontSize: 12, color: SUB, align: "right" }));
  const team = [
    ["Garvit Gupta", "RA2411004010487", "Team Lead · System & AI"],
    ["Venkat Karthik", "RA2411004010437", "Optics & hardware"],
    ["Naman Gautam", "RA2411004010454", "Signal processing & dashboard"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    card(s, x, 2.08, 2.8, 1.05, `member-${i}`, i === 0);
    s.addText([
      { text: team[i][0], options: { bold: true, fontSize: 16, breakLine: true } },
      { text: team[i][1], options: { fontSize: 11, color: SUB, breakLine: true } },
      { text: team[i][2], options: { fontSize: 11, color: ORANGE } },
    ], body({ x: x + 0.2, y: 2.08, w: 2.45, h: 1.05, valign: "middle" }));
  }
  s.addText("Every tunnel already needs a fibre. Let's make it a lifeline.", body({ x: 0.5, y: 3.22, w: 9, h: 0.4, fontSize: 20, italic: true, fontFace: THEME.headFontFace }));
  s.addImage({ data: await tunnelImg(2000, 395), x: 0, y: 3.65, w: 10, h: 1.975, altText: "Tunnel cut-away with the glowing fibre" });
  s.addNotes("Thank the judges. Offer the live knock demo if there is a later round.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
