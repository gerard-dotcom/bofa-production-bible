// ─────────────────────────────────────────────────────────────────────────────
//  Sharon Miller — Executive Overview Deck v2
//  For Sharon Miller's team — June 25, 2026
//  Tongal "best in class" template (44 Farms style)
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require('/sessions/confident-gallant-feynman/docx_work/node_modules/pptxgenjs');

const C = {
  white:     "FFFFFF",
  panelBlue: "E6F4F9",
  teal:      "7ECBE3",
  tealDark:  "4BA8C5",
  green:     "71D897",
  titleGray: "4A4A4A",
  bodyGray:  "555555",
  lightGray: "888888",
  ruleGray:  "CCCCCC",
  photoGray: "D5E8EF",
  photoLbl:  "7ECBE3",
  bofaBlue:  "012169",
  bofaRed:   "E31837",
  darkBg:    "0D1F2D",
};
const FONT  = "Calibri";
const FONT2 = "Calibri Light";
const PG_W  = 10;
const PG_H  = 5.625;

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.title = 'Sharon Miller — Executive Overview';
let pg = 1;

function rightPanel(s) {
  s.addShape(pres.shapes.RECTANGLE, { x: 8.1, y: 0, w: 1.9, h: PG_H, fill: { color: C.panelBlue }, line: { color: C.panelBlue, width: 0 } });
}
function pageNum(s, n) {
  s.addText(String(n), { x: 0, y: PG_H - 0.28, w: PG_W, h: 0.22, fontSize: 9, color: C.lightGray, align: "center", fontFace: FONT, margin: 0 });
}
function slideTitle(s, title, y) {
  s.addText(title, { x: 0.5, y: y || 0.38, w: 7.4, h: 0.5, fontSize: 22, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false });
}
function hRule(s, y) {
  s.addShape(pres.shapes.LINE, { x: 0.5, y, w: 7.4, h: 0, line: { color: C.ruleGray, width: 0.5 } });
}
function body(s, text, x, y, w, h, opts) {
  s.addText(text, Object.assign({ x, y, w, h, fontSize: 11, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 }, opts || {}));
}
function photoBox(s, x, y, w, h, label) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: C.photoGray }, line: { color: C.teal, width: 0.5 } });
  s.addText(label || "[PHOTO]", { x, y, w, h, fontSize: 9, color: C.photoLbl, align: "center", valign: "middle", italic: true, fontFace: FONT, margin: 4 });
}
function bofaLogo(s, x, y) {
  s.addText("BANK OF AMERICA", { x, y, w: 2.5, h: 0.3, fontSize: 13, bold: true, color: C.bofaBlue, fontFace: "Arial", margin: 0 });
  [0, 0.07, 0.14].forEach((dy, i) => {
    s.addShape(pres.shapes.RECTANGLE, { x: x + 2.55, y: y + 0.03 + dy, w: 0.32, h: 0.05, fill: { color: [C.bofaRed, C.white, C.bofaBlue][i] }, line: { color: [C.bofaRed, C.white, C.bofaBlue][i], width: 0 } });
  });
}
function ccLogo(s, x, y) {
  s.addText("CREATORS", { x, y, w: 1.4, h: 0.22, fontSize: 11, bold: true, color: C.titleGray, fontFace: "Arial", charSpacing: 1, margin: 0 });
  s.addText("COLLAB",   { x, y: y + 0.2, w: 1.4, h: 0.22, fontSize: 11, color: C.teal, fontFace: "Arial", charSpacing: 1, margin: 0 });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 1 — COVER
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  bofaLogo(s, 0.5, 0.45);
  s.addText("Charlotte", { x: 0.5, y: 1.15, w: 4.0, h: 0.6, fontSize: 36, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false });
  s.addText("Business Banking", { x: 0.5, y: 1.72, w: 4.0, h: 0.55, fontSize: 30, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false });
  s.addText("Growth Tour", { x: 0.5, y: 2.22, w: 4.0, h: 0.55, fontSize: 30, bold: true, color: C.teal, fontFace: FONT2, margin: 0 });
  s.addText("PREPARED FOR  |  Sharon Miller & Team", { x: 0.5, y: 2.9, w: 4.0, h: 0.28, fontSize: 12, color: C.lightGray, fontFace: FONT, italic: true, margin: 0 });

  // Label badge
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 3.28, w: 2.6, h: 0.32, fill: { color: C.teal }, line: { color: C.teal, width: 0 } });
  s.addText("EXECUTIVE OVERVIEW  ·  JUNE 25", { x: 0.5, y: 3.28, w: 2.6, h: 0.32, fontSize: 10, bold: true, color: C.white, align: "center", valign: "middle", fontFace: FONT, charSpacing: 1, margin: 0 });

  photoBox(s, 4.65, 0.35, 5.15, 4.35, "[PHOTO: Charlotte, NC\nBofA Growth Tour event]");
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 4.85, w: 4.0, h: 0, line: { color: C.ruleGray, width: 0.5 } });
  ccLogo(s, 0.5, 4.98);
  s.addShape(pres.shapes.LINE, { x: 2.1, y: 4.95, w: 0, h: 0.48, line: { color: C.ruleGray, width: 0.5 } });
  s.addText("PRODUCTION BOOK V1", { x: 2.3, y: 4.98, w: 3.2, h: 0.22, fontSize: 9.5, color: C.bodyGray, fontFace: FONT, margin: 0 });
  s.addText("Last Edited  |  June 2026", { x: 2.3, y: 5.2, w: 3.2, h: 0.22, fontSize: 9.5, color: C.lightGray, fontFace: FONT, margin: 0 });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 2 — CONTACT INFO
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CONTACT INFO");
  hRule(s, 0.93);

  const cols = [
    {
      head: "AGENCY — TONGAL",
      lines: [
        "SCOTT KILLINGER  |  VP PRODUCTION",
        "310.505.1599", "scottk@tongal.com", "",
        "CATHERINE CHIOCCHI  |  ASSOC. PRODUCER",
        "614.512.7162", "catherine@tongal.com"
      ]
    },
    {
      head: "PRODUCTION — CREATORS COLLAB",
      lines: [
        "GERARD LITTLEJOHN  |  EXEC PRODUCER",
        "704.773.9991", "gerard@creators-collab.com", "",
        "ERNIE PIERCE  |  DIRECTOR",
        "785.317.9713", "ernie@rosewoodmediahouse.com"
      ]
    },
  ];
  const xPos = [0.5, 4.2];
  cols.forEach((col, i) => {
    const x = xPos[i];
    s.addText(col.head, { x, y: 1.08, w: 3.5, h: 0.45, fontSize: 8, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.3, margin: 0 });
    s.addShape(pres.shapes.LINE, { x, y: 1.56, w: 3.4, h: 0, line: { color: C.teal, width: 0.5 } });
    col.lines.forEach((ln, j) => {
      const isBold = j === 0 || j === 4;
      const isEmail = ln.includes("@");
      s.addText(ln, { x, y: 1.66 + j * 0.32, w: 3.5, h: 0.3, fontSize: isBold ? 9 : 8.5, bold: isBold, color: isEmail ? C.tealDark : C.bodyGray, fontFace: FONT, margin: 0, wrap: true });
    });
  });

  // BofA client contact
  s.addText("CLIENT — BANK OF AMERICA", { x: 0.5, y: 4.0, w: 7.4, h: 0.26, fontSize: 8, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.3, margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 4.28, w: 7.4, h: 0, line: { color: C.teal, width: 0.5 } });
  s.addText("TAM NGO  |  SVP, BUSINESS BANKING MARKETING", { x: 0.5, y: 4.38, w: 7.4, h: 0.28, fontSize: 9, bold: true, color: C.bodyGray, fontFace: FONT, margin: 0 });
  s.addText("tam.ngo@bofa.com", { x: 0.5, y: 4.65, w: 7.4, h: 0.26, fontSize: 8.5, color: C.tealDark, fontFace: FONT, margin: 0 });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 3 — SHARON'S DAY AT A GLANCE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "JUNE 25, 2026  —  SHARON'S DAY AT A GLANCE");
  hRule(s, 0.93);

  s.addText("All times approximate — final schedule confirmed via Run of Show from BofA/Tongal.", {
    x: 0.5, y: 1.0, w: 7.4, h: 0.22, fontSize: 9, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });

  const schedule = [
    ["CALL TIME",          "9:30AM",         "EVENT VENUE — Charlotte, NC (address TBD)", true],
    ["9:30 – 10:30AM",     "",               "Hair & Makeup", false],
    ["10:30 – 11:30AM",    "INTERVIEW",      "CEO Interview — event venue. Two cameras, pre-approved questions.", false],
    ["11:30AM – 12:00PM",  "",               "Directed b-roll with business owners + event coverage", false],
    ["12:00 – 1:00PM",     "",               "Lunch", false],
    ["1:00PM",             "",               "Sharon transitions to BofA Corporate Center (transportation TBD)", false],
    ["1:30 – 3:00PM",      "VO SESSION",     "Executive VO — BofA Corporate Center. BofA internal team leads. Approved script.", false],
    ["SHARON WRAPS",       "~3:00PM",        "Schedule subject to change pending final Run of Show", true],
  ];

  schedule.forEach((row, i) => {
    const y = 1.3 + i * 0.52;
    const isHead = row[3];
    const bgColor = isHead ? C.teal : C.panelBlue;
    const textColor = isHead ? C.white : C.teal;

    s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 1.55, h: 0.44, fill: { color: bgColor }, line: { color: C.teal, width: 0.3 } });
    s.addText(row[0], { x: 0.5, y, w: 1.55, h: 0.44, fontSize: 8, bold: isHead, color: textColor, align: "center", valign: "middle", fontFace: FONT, margin: 0, wrap: true });

    if (row[1]) {
      s.addShape(pres.shapes.RECTANGLE, { x: 2.15, y: y + 0.06, w: 1.05, h: 0.28, fill: { color: C.teal }, line: { color: C.teal, width: 0 } });
      s.addText(row[1], { x: 2.15, y: y + 0.06, w: 1.05, h: 0.28, fontSize: 7.5, bold: true, color: C.white, align: "center", valign: "middle", fontFace: FONT, margin: 0 });
    }

    s.addText(row[2], { x: row[1] ? 3.3 : 2.15, y, w: row[1] ? 4.6 : 5.75, h: 0.44, fontSize: 10, color: isHead ? C.titleGray : C.bodyGray, bold: isHead, fontFace: FONT, margin: 0, valign: "middle", wrap: true });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 4 — INTERVIEW STYLE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "INTERVIEW APPROACH");
  hRule(s, 0.93);

  s.addText("Authentic. Composed. Purposeful. Engaging.", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.35, fontSize: 16, bold: true, color: C.teal, fontFace: FONT, italic: true, margin: 0
  });

  body(s,
    `Our goal is to let Sharon's natural authority and genuine passion for people-first banking speak for itself.

By asking thoughtful, open-ended questions and creating the right environment on set, Sharon's leadership and authentic connection to Bank of America's mission come through naturally — not as a scripted pitch, but as a real conversation.

The setup is designed specifically around her comfort and appearance: cool, bright, flattering lighting that reads clean and polished on any screen. Two camera angles for editorial flexibility. Broadcast-quality audio.

The interview is not a performance. It is a conversation. We come in with questions. She leads with her expertise and warmth. That's the setup.`,
    0.5, 1.52, 4.2, 3.2
  );

  photoBox(s, 4.8, 1.08, 3.1, 3.7, "[PHOTO: Sharon Miller\nsetup / lighting reference]");
  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 5 — INTERVIEW QUESTIONS
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "INTERVIEW QUESTIONS  //  SHARON MILLER");
  hRule(s, 0.93);

  const qs = [
    "Can you tell us your name and your role at Bank of America?",
    "What does the Business Banking Growth Tour mean — both for BofA and for the communities you're visiting?",
    "What do you love most about your role?",
    "What impresses you most when you walk into a room full of business owners like this?",
    "How does Bank of America show up differently for small and mid-size businesses?",
    "What specific resources does BofA offer to help businesses grow — from startup through scale?",
    "Beyond products — what does a truly relationship-driven banking partnership look like?",
    "Why Charlotte? Why this community, this moment?",
    "These business owners have a people-first way of operating — how does that mirror BofA's approach?",
    "What does success look like for Bank of America at the end of this Growth Tour?",
    "What is Bank of America's north star purpose?",
  ];

  qs.forEach((q, i) => {
    s.addText(`${i + 1}.  ${q}`, { x: 0.5, y: 1.1 + i * 0.39, w: 7.45, h: 0.38, fontSize: 10.5, color: C.bodyGray, fontFace: FONT, margin: 0, wrap: true });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 6 — CAMERA & LIGHTING SPEC
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CAMERA & LIGHTING  //  SHARON MILLER");
  s.addText("This setup has been designed specifically for Sharon. Kaya Comrie (DP) will build and test lighting before Sharon arrives on set.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26, fontSize: 9.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.24);

  const specs = [
    { head: "OVERALL LOOK", body: "High-key, bright, editorial — NOT cinematic or dramatic. Think national TV interview, not film. Cool, clean, sophisticated." },
    { head: "COLOR TEMPERATURE", body: "Cool undertones — 5600K to 6500K (daylight). No warm or tungsten gels. Background reads clean white or cool neutral." },
    { head: "KEY LIGHT", body: "Large, soft source — 4x4 Kino Flo or large softbox. Slightly elevated, camera-adjacent. No hard edge falloff on face." },
    { head: "FILL & SHADOWS", body: "Heavy fill — near 1:1 ratio. Zero visible shadows on face. No Rembrandt. No side-lit drama. Flat and flattering." },
    { head: "BACKGROUND", body: "Light, clean, neutral — not dark or moody. Bright interior or curated backdrop. Nothing distracting behind her head." },
    { head: "COLOR GRADE", body: "Cool and restrained. No warm LUTs or high-contrast grades. Target: clean broadcast-adjacent look, cool/neutral skin tones." },
  ];

  specs.forEach((sp, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = col === 0 ? 0.5 : 4.1;
    const y = 1.38 + row * 1.32;
    s.addText(sp.head, { x, y, w: 3.38, h: 0.26, fontSize: 9.5, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.3, margin: 0 });
    s.addShape(pres.shapes.LINE, { x, y: y + 0.28, w: 3.38, h: 0, line: { color: C.teal, width: 0.5 } });
    s.addText(sp.body, { x, y: y + 0.38, w: 3.38, h: 0.84, fontSize: 10, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 7 — WARDROBE GUIDE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "WARDROBE GUIDE");
  hRule(s, 0.93);

  s.addText("Dress as you would for any executive engagement — be yourself, and dress in a way that reflects your confidence and personality.", {
    x: 0.5, y: 1.05, w: 7.4, h: 0.42, fontSize: 12, color: C.bodyGray, fontFace: FONT, italic: true, wrap: true, margin: 0
  });

  const dos = [
    "Business attire — polished and professional, true to your personal style",
    "Solid colors work best on camera. BofA brand colors (navy/red) are welcome as primary or accent",
    "Bring your interview outfit ironed and ready — do not wear it en route",
    "Simple, classic jewelry is fine — understated works best on camera",
  ];

  const donts = [
    "Avoid highly patterned fabrics — stripes, plaids, fine lines, and polka dots create visual noise on camera",
    "Avoid all-white or all-grey outfits unless they are accent colors",
    "Avoid noisy jewelry or bracelets that may interfere with audio recording",
    "Avoid prominent logos on clothing",
  ];

  s.addText("DO", { x: 0.5, y: 1.6, w: 3.38, h: 0.3, fontSize: 11, bold: true, color: C.teal, fontFace: FONT, charSpacing: 1, margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 1.9, w: 3.38, h: 0, line: { color: C.teal, width: 0.5 } });
  dos.forEach((d, i) => {
    s.addText(`·  ${d}`, { x: 0.5, y: 2.0 + i * 0.52, w: 3.38, h: 0.48, fontSize: 10.5, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
  });

  s.addText("AVOID", { x: 4.1, y: 1.6, w: 3.8, h: 0.3, fontSize: 11, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 1, margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 4.1, y: 1.9, w: 3.8, h: 0, line: { color: C.ruleGray, width: 0.5 } });
  donts.forEach((d, i) => {
    s.addText(`·  ${d}`, { x: 4.1, y: 2.0 + i * 0.52, w: 3.8, h: 0.48, fontSize: 10.5, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 8 — THANK YOU
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.darkBg };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: PG_W, h: PG_H, fill: { color: C.darkBg }, line: { color: C.darkBg, width: 0 } });

  // Teal accent bar along left edge
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: PG_H, fill: { color: C.teal }, line: { color: C.teal, width: 0 } });

  s.addText("Thank you,\nSharon.", { x: 0.5, y: 1.2, w: 6, h: 1.5, fontSize: 48, bold: false, color: C.white, fontFace: FONT2, margin: 0 });
  s.addText("We're looking forward to June 25.", {
    x: 0.5, y: 2.9, w: 5.5, h: 0.4, fontSize: 15, color: C.teal, fontFace: FONT, italic: true, margin: 0
  });
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 3.45, w: 4.0, h: 0, line: { color: "3A5068", width: 0.5 } });
  s.addText([
    { text: "GERARD LITTLEJOHN  |  EXECUTIVE PRODUCER\n", options: { bold: true, breakLine: true } },
    { text: "gerard@creators-collab.com\n", options: { breakLine: true } },
    { text: "www.creators-collab.com", options: {} },
  ], { x: 0.5, y: 3.6, w: 5.5, h: 0.8, fontSize: 10, color: C.lightGray, fontFace: FONT, margin: 0 });
}

// ─────────────────────────────────────────────────────────────────────────────
pres.writeFile({ fileName: "/sessions/confident-gallant-feynman/mnt/outputs/CC_BofA_Sharon_v2.pptx" })
  .then(() => console.log("Sharon v2 done."))
  .catch(e => { console.error(e); process.exit(1); });
