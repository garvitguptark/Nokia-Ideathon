// Builds TunnelLifeline deck. Run: NODE_PATH=<dir with pptxgenjs etc> node deck/build.js <applyThemePath>
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa6");
const { applyTheme } = require(process.argv[2]);

const OUT = path.join(__dirname, "..", "TunnelLifeline_TeamBackscatter.pptx");
const TEAM = "Team Backscatter";

const THEME = {
  name: "TunnelLifeline",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1C2127", lt1: "FFFFFF", dk2: "2E3640", lt2: "F1F3F5",
    accent1: "FF7A1A", // hi-vis orange
    accent2: "22B8CF", // fibre light
    accent3: "7A8591", // grey
    accent4: "E03131", // alarm red
    accent5: "2F9E44", // ok green
    accent6: "F59F00", // amber
    hlink: "22B8CF", folHlink: "7A8591",
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "TunnelLifeline – Nokia Ideathon 2026";
pres.author = TEAM;
const C = pres.SchemeColor;

async function icon(name, hex) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(fa[name], { color: "#" + hex, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// Icon inside a filled circle — the deck's motif.
async function circleIcon(slide, name, x, y, d, fill = C.accent1, iconHex = "FFFFFF") {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: `icon-bg-${name}` });
  const p = d * 0.25;
  slide.addImage({ data: await icon(name, iconHex), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: name.replace(/^Fa/, "") });
}

const footer = { text: { text: `TunnelLifeline  ·  ${TEAM}  ·  Nokia Ideathon 2026`, options: { x: 0.5, y: 5.2, w: 6, h: 0.3, fontSize: 10, color: C.accent3, margin: 0 } } };

pres.defineSlideMaster({
  title: "DARK",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 1.3, w: 9, h: 1.0, fontSize: 54, bold: true, color: C.background1, margin: 0, valign: "bottom", align: "left" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.75, fontSize: 32, bold: true, color: C.text1, margin: 0, valign: "middle", align: "left" }, text: "" } },
    footer,
  ],
  slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.3, fontSize: 10, color: C.accent3, align: "right" },
});

const body = (o) => Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top" }, o);

(async () => {
  // ---------- 1. Title ----------
  pres.addSection({ title: "Idea" });
  let s = pres.addSlide({ masterName: "DARK", sectionTitle: "Idea" });
  s.addText("NOKIA IDEATHON 2026  ·  FOCUS AREA: FIBRE SENSING + AI", body({ x: 0.5, y: 0.7, w: 9, h: 0.35, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2 }));
  s.addText("TunnelLifeline", { placeholder: "title" });
  s.addText("One fibre that warns before a tunnel collapses, finds the collapse when it happens, and lets trapped workers talk to rescuers", body({ x: 0.5, y: 2.45, w: 8.2, h: 0.9, fontSize: 20, color: C.background2 }));
  // fibre-with-light-pulses motif
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 3.8, w: 9, h: 0, line: { color: C.accent2, width: 1.5 } });
  for (const [px, d] of [[3.1, 0.14], [5.6, 0.2], [8.2, 0.14]]) s.addShape(pres.shapes.OVAL, { x: px, y: 3.8 - d / 2, w: d, h: d, fill: { color: C.accent2 }, line: { type: "none" } });
  s.addText([
    { text: TEAM, options: { bold: true, color: C.background1, breakLine: true } },
    { text: "SRM Institute of Science and Technology, Kattankulathur", options: { color: C.background2 } },
  ], body({ x: 0.5, y: 4.15, w: 9, h: 0.7, fontSize: 14 }));
  s.addNotes("Open with the hook: every tunnel under construction already runs a fibre cable. We turn that cable into a sensor that warns, locates and listens.");

  // ---------- 2. Problem ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Idea" });
  s.addText("When a tunnel collapses", { placeholder: "title" });
  const stats = [
    ["41", "workers trapped in the Silkyara tunnel, Uttarakhand (Nov 2023)"],
    ["17", "days before all 41 were brought out"],
    ["8", "workers trapped in the SLBC tunnel, Telangana (Feb 2025)"],
  ];
  const pains = [
    ["FaTriangleExclamation", "No warning", "The roof gives way without an alarm. The crew finds out when it falls."],
    ["FaEyeSlash", "No location", "Rescuers can't see where the collapse is, or where people are behind it."],
    ["FaVolumeXmark", "No voice", "Radios die in rock. At Silkyara, contact depended on one 4-inch pipe."],
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.25 + i * 1.25;
    s.addText(stats[i][0], body({ x: 0.5, y, w: 1.35, h: 1.05, fontSize: 48, bold: true, color: C.accent1, fontFace: THEME.headFontFace, valign: "middle" }));
    s.addText(stats[i][1], body({ x: 1.9, y, w: 2.3, h: 1.05, valign: "middle" }));
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 4.6, y, w: 4.9, h: 1.05, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: `pain-${i}` });
    await circleIcon(s, pains[i][0], 4.78, y + 0.22, 0.6, C.text1);
    s.addText([
      { text: pains[i][1], options: { bold: true, fontSize: 16, breakLine: true } },
      { text: pains[i][2], options: { fontSize: 14 } },
    ], body({ x: 5.6, y: y + 0.1, w: 3.75, h: 0.9, valign: "middle" }));
  }
  s.addNotes("Two collapses in two years. India is building more road, rail, metro and hydro tunnels than ever, and the same three gaps show up every time: no warning, no location, no communication.");

  // ---------- 3. Solution ----------
  pres.addSection({ title: "Solution" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Solution" });
  s.addText("One fibre, three jobs", { placeholder: "title" });
  const jobs = [
    ["BEFORE", "FaBell", "Warn", "Hears micro-cracking in the rock. When the crack rate climbs, it raises an evacuation alert.", false],
    ["DURING", "FaLocationDot", "Locate", "Pinpoints the collapse to about 10 m within seconds, so rescue starts at the right spot.", false],
    ["AFTER", "FaEarListen", "Listen", "Trapped workers knock a simple code on pipe or rock. AI decodes it: “4 alive, need water”.", true],
  ];
  for (let i = 0; i < 3; i++) {
    const [when, ic, head, desc, dark] = jobs[i];
    const x = 0.5 + i * 3.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.25, w: 2.8, h: 3.0, rectRadius: 0.1, fill: { color: dark ? C.text1 : C.background2 }, line: { type: "none" }, objectName: `job-${head}` });
    s.addText(when, body({ x: x + 0.25, y: 1.45, w: 2.3, h: 0.3, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2 }));
    await circleIcon(s, ic, x + 0.25, 1.85, 0.75);
    s.addText(head, body({ x: x + 0.25, y: 2.75, w: 2.3, h: 0.45, fontSize: 22, bold: true, color: dark ? C.background1 : C.text1, fontFace: THEME.headFontFace }));
    s.addText(desc, body({ x: x + 0.25, y: 3.2, w: 2.35, h: 0.95, color: dark ? C.background2 : C.text1 }));
  }
  s.addText("No electronics inside the tunnel: just the fibre that is already laid for communications.", body({ x: 0.5, y: 4.45, w: 9, h: 0.45, fontSize: 16, italic: true, color: C.text2, valign: "middle" }));
  s.addNotes("The key idea: one passive fibre cable does three jobs across the whole life of the tunnel. The third job, letting survivors talk, is what nobody else does.");

  // ---------- 4. How it works ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Solution" });
  s.addText("How it works", { placeholder: "title" });
  s.addShape(pres.shapes.RECTANGLE, { x: 1.7, y: 1.2, w: 7.8, h: 1.95, fill: { color: C.text2 }, line: { type: "none" }, objectName: "rock" });
  s.addShape(pres.shapes.RECTANGLE, { x: 1.7, y: 1.75, w: 7.8, h: 0.85, fill: { color: C.background2 }, line: { type: "none" }, objectName: "tunnel-bore" });
  s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: 5.75, y: 1.75, w: 1.3, h: 0.85, fill: { color: C.text2 }, line: { type: "none" }, objectName: "collapse-rubble" });
  s.addShape(pres.shapes.LINE, { x: 1.7, y: 2.5, w: 7.6, h: 0, line: { color: C.accent3, width: 4 }, objectName: "utility-pipe" });
  s.addShape(pres.shapes.LINE, { x: 1.45, y: 2.4, w: 7.85, h: 0, line: { color: C.accent2, width: 2 }, objectName: "fibre" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 2.05, w: 0.95, h: 0.65, rectRadius: 0.06, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "interrogator" });
  s.addText("DAS box", body({ x: 0.5, y: 2.05, w: 0.95, h: 0.65, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle" }));
  const hat = await icon("FaHelmetSafety", THEME.colors.accent1);
  for (const hx of [7.75, 8.2, 8.65]) s.addImage({ data: hat, x: hx, y: 1.88, w: 0.36, h: 0.36, altText: "Trapped worker" });
  const caps = [[0.2, 1.6, "Interrogator + edge AI, outside the tunnel"], [5.3, 2.2, "Collapse point, located to ~10 m"], [7.5, 2.0, "Trapped crew knocks a code"]];
  for (const [cx, cw, t] of caps) s.addText(t, body({ x: cx, y: 3.22, w: cw, h: 0.4, fontSize: 11, color: C.text2, align: "center" }));
  s.addText("Fibre (blue) clamped to the utility pipe (grey)", body({ x: 1.85, y: 1.83, w: 3.6, h: 0.3, fontSize: 11, color: C.text2 }));
  const steps = [
    "Laser pulses travel down the fibre; every metre reflects a little light back.",
    "A crack, collapse or knock shakes the fibre and changes that echo at an exact distance.",
    "Edge AI names the event and where it is, then alerts the site office and rescuers.",
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    s.addShape(pres.shapes.OVAL, { x, y: 3.8, w: 0.45, h: 0.45, fill: { color: C.accent1 }, line: { type: "none" } });
    s.addText(String(i + 1), body({ x, y: 3.8, w: 0.45, h: 0.45, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" }));
    s.addText(steps[i], body({ x: x + 0.6, y: 3.8, w: 2.3, h: 1.1 }));
  }
  s.addNotes("This is Distributed Acoustic Sensing (DAS). The interrogator fires laser pulses into an ordinary telecom fibre and reads the Rayleigh backscatter. Any vibration changes the backscatter at that exact distance, so the whole cable becomes thousands of microphones, every few metres.");

  // ---------- 5. Built to survive ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Solution" });
  s.addText("Built to survive the collapse", { placeholder: "title" });
  const surv = [
    ["FaPlug", "Brains stay outside", "The interrogator sits at the portal, never under the rubble."],
    ["FaLink", "Fibre rides on the pipe", "At Silkyara the pipe survived. Knocks on steel carry a long way."],
    ["FaBolt", "Even a cut fibre helps", "The break point itself marks the collapse face to within metres."],
    ["FaWaveSquare", "The intact fibre keeps listening", "Knocks travel through rock and pipe to the fibre right up to the debris."],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.25 + i * 0.92;
    await circleIcon(s, surv[i][0], 0.5, y + 0.05, 0.6);
    s.addText([
      { text: surv[i][1], options: { bold: true, fontSize: 16, breakLine: true } },
      { text: surv[i][2], options: { fontSize: 14 } },
    ], body({ x: 1.3, y, w: 4.6, h: 0.8, valign: "middle" }));
  }
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.3, y: 1.25, w: 3.2, h: 3.65, rectRadius: 0.1, fill: { color: C.text1 }, line: { type: "none" }, objectName: "quote-card" });
  s.addText([
    { text: "A rescue team's first two questions:", options: { fontSize: 14, color: C.background2, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Where is it, and is anyone alive?", options: { fontSize: 24, bold: true, color: C.background1, fontFace: THEME.headFontFace, breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "TunnelLifeline answers both within seconds.", options: { fontSize: 16, bold: true, color: C.accent1 } },
  ], body({ x: 6.6, y: 1.5, w: 2.65, h: 3.15, valign: "middle" }));
  s.addNotes("Judges will ask: won't the collapse destroy the sensor? Answer: the electronics are outside; the fibre is armoured and clamped to the utility pipe, which is what survived at Silkyara; and even when the fibre breaks, the break tells us exactly where the collapse face is, while the intact fibre up to the debris still hears knocks carried through the pipe and rock.");

  // ---------- 6. Tap code ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Solution" });
  s.addText("Talking through the rock", { placeholder: "title" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 1.25, w: 4.7, h: 3.65, rectRadius: 0.1, fill: { color: C.background1 }, line: { color: C.accent1, width: 2.5 }, objectName: "tap-card" });
  s.addText("TAP CODE: knock on pipe or rock", body({ x: 0.75, y: 1.42, w: 4.3, h: 0.35, fontSize: 14, bold: true, color: C.accent1, charSpacing: 1 }));
  const codes = [
    [[4], "Number of knocks = people alive"],
    [[3, 3, 3], "Injured: need medical help"],
    [[2, 2], "Need air or water"],
    [[5], "We hear you (fast knocks)"],
  ];
  for (let r = 0; r < 4; r++) {
    const y = 1.95 + r * 0.72;
    let dx = 0.75;
    for (const g of codes[r][0]) {
      for (let k = 0; k < g; k++) {
        s.addShape(pres.shapes.OVAL, { x: dx, y: y + 0.12, w: 0.15, h: 0.15, fill: { color: C.text1 }, line: { type: "none" } });
        dx += 0.17;
      }
      dx += 0.1;
    }
    s.addText(codes[r][1], body({ x: 2.75, y, w: 2.3, h: 0.45, valign: "middle", bold: r === 0 }));
  }
  s.addText("What the AI does", body({ x: 5.6, y: 1.25, w: 3.9, h: 0.4, fontSize: 18, bold: true, fontFace: THEME.headFontFace }));
  s.addText([
    { text: "Separates human knocks from drilling, blasting and rockfall", options: { bullet: true, breakLine: true } },
    { text: "Groups knocks by rhythm to read the code", options: { bullet: true, breakLine: true } },
    { text: "Confirms only when the message repeats, so no false hope", options: { bullet: true, breakLine: true } },
    { text: "Rescuers reply by hammering on the pipe; the crew hears it", options: { bullet: true } },
  ], body({ x: 5.6, y: 1.75, w: 3.9, h: 2.2, paraSpaceAfter: 6 }));
  s.addText("The card goes up at every work face and into safety induction, like a fire drill.", body({ x: 5.6, y: 4.1, w: 3.9, h: 0.75, italic: true, color: C.text2 }));
  s.addNotes("Low-tech on the worker side, high-tech on the rescue side. Workers need no device and no battery: a stone or spanner on the pipe is enough.");

  // ---------- 7. AI pipeline ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Solution" });
  s.addText("The AI inside", { placeholder: "title" });
  const flow = [["Raw fibre signal", "vibration vs distance"], ["Spectrogram", "time × frequency"], ["Lightweight CNN", "on the edge box"], ["Event + location", "what, where, how sure"]];
  for (let i = 0; i < 4; i++) {
    const x = 0.5 + i * 2.35, last = i === 3;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.25, w: 1.95, h: 0.95, rectRadius: 0.08, fill: { color: last ? C.accent1 : C.background2 }, line: { type: "none" }, objectName: `flow-${i}` });
    s.addText([
      { text: flow[i][0], options: { bold: true, fontSize: 14, breakLine: true } },
      { text: flow[i][1], options: { fontSize: 12 } },
    ], body({ x: x + 0.1, y: 1.25, w: 1.75, h: 0.95, align: "center", valign: "middle", color: last ? C.background1 : C.text1 }));
    if (i < 3) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.0, y: 1.6, w: 0.3, h: 0.25, fill: { color: C.accent3 }, line: { type: "none" } });
  }
  const outs = [
    ["WARN", C.accent6, "Crack rate rising", "Amber, then red: evacuate before the roof goes."],
    ["LOCATE", C.accent4, "Sudden burst or signal break", "“Collapse at 412 m from the portal.”"],
    ["DECODE", C.accent2, "Knock sequence", "“3 alive · need medical help”"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.5, w: 2.8, h: 1.5, rectRadius: 0.08, fill: { color: C.text1 }, line: { type: "none" }, objectName: `out-${outs[i][0]}` });
    s.addText([
      { text: outs[i][0], options: { bold: true, fontSize: 16, color: outs[i][1], charSpacing: 2, breakLine: true } },
      { text: outs[i][2], options: { bold: true, fontSize: 14, color: C.background1, breakLine: true } },
      { text: outs[i][3], options: { fontSize: 14, color: C.background2 } },
    ], body({ x: x + 0.2, y: 2.6, w: 2.45, h: 1.3, valign: "middle" }));
  }
  s.addText([
    { text: "Event classes: ", options: { bold: true } },
    { text: "rock crack · machinery · blasting · vehicle · footsteps · human knock", options: { breakLine: true } },
    { text: "Runs offline at the portal, so it keeps working even if the network is down.", options: { color: C.text2 } },
  ], body({ x: 0.5, y: 4.25, w: 9, h: 0.7 }));
  s.addNotes("The model is small enough for a Raspberry Pi or Jetson. Training data: public DAS datasets plus our own lab recordings, with synthetic knock patterns mixed into real machinery noise.");

  // ---------- 8. Novelty ----------
  pres.addSection({ title: "Case" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Case" });
  s.addText("Why this is new", { placeholder: "title" });
  const Y = "✓", N = "✗", P = "Partly";
  const hdr = (t, hl) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: hl ? C.accent1 : C.text1 }, align: "center" } });
  const rows = [
    ["Early warning", P, N, N, Y],
    ["Locates the collapse", P, N, P, Y],
    ["Talks to survivors", P, P, N, Y],
    ["Survives the collapse", N, N, N, Y],
    ["Powered devices inside", "Many", "Many", "Many", "None"],
  ];
  const tbl = [[{ text: "", options: { fill: { color: C.text1 } } }, hdr("Geophones"), hdr("Radio"), hdr("CCTV"), hdr("TunnelLifeline", true)]];
  rows.forEach((r, i) => tbl.push(r.map((c, j) => ({
    text: c,
    options: { bold: j === 0 || j === 4, align: j === 0 ? "left" : "center", color: j === 4 ? C.accent1 : C.text1, fill: { color: i % 2 ? C.background1 : C.background2 } },
  }))));
  s.addTable(tbl, { x: 0.5, y: 1.25, w: 9, colW: [2.6, 1.55, 1.55, 1.55, 1.75], rowH: 0.4, fontSize: 14, fontFace: THEME.bodyFontFace, border: { type: "none" }, valign: "middle", margin: [0, 0.12, 0, 0.12] });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 3.85, w: 4.4, h: 1.05, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: "none" }, objectName: "exists" });
  s.addText([
    { text: "Already exists: ", options: { bold: true } },
    { text: "fibre sensing for mine micro-seismics, knock-based miner location (research), Indian Railways' Gajraj for elephants." },
  ], body({ x: 0.7, y: 3.85, w: 4.05, h: 1.05, valign: "middle" }));
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y: 3.85, w: 4.4, h: 1.05, rectRadius: 0.08, fill: { color: C.text1 }, line: { type: "none" }, objectName: "new" });
  s.addText([
    { text: "What's new: ", options: { bold: true, color: C.accent1 } },
    { text: "one fibre that warns, locates and listens, a simple knock code, and a pipe-coupled design built to survive.", options: { color: C.background1 } },
  ], body({ x: 5.3, y: 3.85, w: 4.05, h: 1.05, valign: "middle" }));
  s.addNotes("Be upfront about prior art: it makes the novelty claim credible. Individual pieces exist; nobody combines collapse warning, collapse location and survivor communication on a single passive fibre.");

  // ---------- 9. Prototype ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Case" });
  s.addText("Prototype plan (Jan 2027)", { placeholder: "title" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 1.25, w: 4.3, h: 3.65, rectRadius: 0.1, fill: { color: C.background2 }, line: { type: "none" }, objectName: "rig" });
  await circleIcon(s, "FaMicrochip", 0.75, 1.45, 0.5);
  s.addText("Lab rig", body({ x: 1.4, y: 1.45, w: 3, h: 0.5, fontSize: 18, bold: true, valign: "middle", fontFace: THEME.headFontFace }));
  s.addText([
    { text: "Fibre-coupled 1550 nm laser", options: { bullet: true, breakLine: true } },
    { text: "1 km fibre spool + couplers (dual Mach-Zehnder, for location)", options: { bullet: true, breakLine: true } },
    { text: "Photodetector + fast ADC", options: { bullet: true, breakLine: true } },
    { text: "Raspberry Pi 5 running the AI", options: { bullet: true, breakLine: true } },
    { text: "Steel pipe + rock-block test rig", options: { bullet: true } },
  ], body({ x: 0.75, y: 2.05, w: 3.85, h: 1.85, paraSpaceAfter: 3 }));
  s.addText([
    { text: "≈ ₹20–25k estimated", options: { bold: true, color: C.accent1, fontSize: 16, breakLine: true } },
    { text: "At scale: a commercial φ-OTDR DAS box", options: { fontSize: 12, color: C.text2 } },
  ], body({ x: 0.75, y: 4.0, w: 3.85, h: 0.75 }));
  const weeks = [
    ["Build", "Fibre on a steel pipe and rock blocks; first knock signals"],
    ["Record", "Dataset of knocks, drilling, hammering, footsteps"],
    ["Train", "CNN + knock decoder; tune out false alarms"],
    ["Demo", "Knock a code → dashboard: “3 alive · medical · 230 m”"],
  ];
  s.addShape(pres.shapes.LINE, { x: 5.42, y: 1.55, w: 0, h: 2.8, line: { color: C.accent3, width: 1.5 } });
  for (let i = 0; i < 4; i++) {
    const y = 1.3 + i * 0.92;
    s.addShape(pres.shapes.OVAL, { x: 5.3, y: y + 0.13, w: 0.24, h: 0.24, fill: { color: C.accent1 }, line: { type: "none" } });
    s.addText([
      { text: `WEEK ${i + 1}  ·  ${weeks[i][0].toUpperCase()}`, options: { bold: true, fontSize: 12, color: C.accent1, charSpacing: 1, breakLine: true } },
      { text: weeks[i][1], options: { fontSize: 14 } },
    ], body({ x: 5.75, y, w: 3.75, h: 0.82 }));
  }
  s.addNotes("Everything on the lab rig is off-the-shelf. A Mach-Zehnder interferometer detects vibration; using two (dual Mach-Zehnder) lets us estimate where along the fibre the knock happened. In a real tunnel this is replaced by a commercial phase-OTDR DAS interrogator.");

  // ---------- 10. Impact ----------
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Case" });
  s.addText("Impact and scale", { placeholder: "title" });
  s.addText("Where it goes", body({ x: 0.5, y: 1.25, w: 4.3, h: 0.4, fontSize: 18, bold: true, fontFace: THEME.headFontFace }));
  const where = [["FaRoad", "Road tunnels"], ["FaTrain", "Rail tunnels"], ["FaTrainSubway", "Metro tunnels"], ["FaWater", "Hydro & irrigation"], ["FaMountain", "Mines"], ["FaPersonDigging", "Utility tunnels"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.5 + (i % 2) * 2.2, y = 1.8 + Math.floor(i / 2) * 1.0;
    await circleIcon(s, where[i][0], x, y, 0.6);
    s.addText(where[i][1], body({ x: x + 0.72, y, w: 1.4, h: 0.6, valign: "middle" }));
  }
  const big = [["~40 km", "of fibre per interrogator (Indian Railways DAS spec)"], ["1 cable", "for warning, location and rescue comms"]];
  for (let i = 0; i < 2; i++) {
    const x = 5.1 + i * 2.25;
    s.addText(big[i][0], body({ x, y: 1.25, w: 2.1, h: 0.6, fontSize: 32, bold: true, color: C.accent1, fontFace: THEME.headFontFace }));
    s.addText(big[i][1], body({ x, y: 1.85, w: 2.05, h: 0.6, fontSize: 12, color: C.text2 }));
  }
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y: 2.75, w: 4.4, h: 2.15, rectRadius: 0.1, fill: { color: C.text1 }, line: { type: "none" }, objectName: "beyond" });
  s.addText([
    { text: "Same box, more uses", options: { bold: true, fontSize: 16, color: C.accent1, breakLine: true } },
    { text: "After construction, it stays on as permanent tunnel health monitoring.", options: { bullet: true, color: C.background1, breakLine: true } },
    { text: "On telecom routes it becomes FiberGuard: catching digging before a fibre cut, for Nokia's operator customers.", options: { bullet: true, color: C.background1 } },
  ], body({ x: 5.35, y: 2.9, w: 4.0, h: 1.9, paraSpaceAfter: 6, valign: "middle" }));
  s.addNotes("The 40 km figure comes from RDSO's specification for Indian Railways' DAS intrusion detection, which asks for at least 40 km of optical distance per channel. The same platform extends to telecom fibre protection, which is Nokia's core market.");

  // ---------- 11. Team ----------
  pres.addSection({ title: "Team" });
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "Team" });
  s.addText(TEAM, body({ x: 0.5, y: 0.5, w: 9, h: 0.75, fontSize: 36, bold: true, color: C.background1, fontFace: THEME.headFontFace, valign: "middle" }));
  s.addText("SRM Institute of Science and Technology, Kattankulathur  ·  Department of ECE", body({ x: 0.5, y: 1.25, w: 9, h: 0.35, color: C.background2 }));
  const team = [
    ["Garvit Gupta", "RA2411004010487", "Team Lead · System & AI"],
    ["Venkat Karthik", "RA2411004010437", "Optics & hardware"],
    ["Naman Gautam", "RA2411004010454", "Signal processing & dashboard"],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.5 + i * 3.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.9, w: 2.8, h: 1.55, rectRadius: 0.1, fill: { color: C.text2 }, line: { type: "none" }, objectName: `member-${i}` });
    await circleIcon(s, "FaHelmetSafety", x + 0.2, 2.05, 0.5);
    s.addText([
      { text: team[i][0], options: { bold: true, fontSize: 16, color: C.background1, breakLine: true } },
      { text: team[i][1], options: { fontSize: 12, color: C.background2, breakLine: true } },
      { text: team[i][2], options: { fontSize: 12, color: C.accent1 } },
    ], body({ x: x + 0.2, y: 2.65, w: 2.45, h: 0.75 }));
  }
  s.addText("Every tunnel already needs a fibre. Let's make it a lifeline.", body({ x: 0.5, y: 3.85, w: 9, h: 0.5, fontSize: 22, italic: true, color: C.background1, fontFace: THEME.headFontFace }));
  s.addText("Contact: garvit.gupta.rk@gmail.com", body({ x: 0.5, y: 4.55, w: 9, h: 0.35, fontSize: 12, color: C.background2 }));
  s.addNotes("Thank the judges. Offer the live knock demo if there is a later round.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})();
