// ─────────────────────────────────────────────────────────────────────────────
//  BofA Internal Production Brief — Sharon Miller VO
//  For BofA's internal production team
//  Tongal "best in class" template
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require('/sessions/confident-gallant-feynman/docx_work/node_modules/pptxgenjs');

const C = {
  white:     "FFFFFF",
  panelBlue: "E6F4F9",
  teal:      "7ECBE3",
  tealDark:  "4BA8C5",
  titleGray: "4A4A4A",
  bodyGray:  "555555",
  lightGray: "888888",
  ruleGray:  "CCCCCC",
  photoGray: "D5E8EF",
  photoLbl:  "7ECBE3",
  bofaBlue:  "012169",
  bofaRed:   "E31837",
  darkBg:    "0D1F2D",
  warnYellow:"F5A623",
};
const FONT  = "Calibri";
const FONT2 = "Calibri Light";
const PG_W  = 10;
const PG_H  = 5.625;

let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.title = 'BofA Internal — Sharon Miller VO Production Brief';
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
function sectionTag(s, text, x, y) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: 1.6, h: 0.28, fill: { color: C.bofaBlue }, line: { color: C.bofaBlue, width: 0 } });
  s.addText(text, { x, y, w: 1.6, h: 0.28, fontSize: 8, bold: true, color: C.white, align: "center", valign: "middle", fontFace: FONT, charSpacing: 0.5, margin: 0 });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 1 — COVER
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  bofaLogo(s, 0.5, 0.45);

  s.addText("Sharon Miller", { x: 0.5, y: 1.2, w: 4.0, h: 0.6, fontSize: 36, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false });
  s.addText("VO", { x: 0.5, y: 1.75, w: 4.0, h: 0.55, fontSize: 30, bold: false, color: C.teal, fontFace: FONT2, margin: 0 });
  s.addText("Production Brief", { x: 0.5, y: 2.22, w: 4.0, h: 0.55, fontSize: 30, bold: true, color: C.titleGray, fontFace: FONT2, margin: 0 });
  s.addText("PREPARED FOR  |  BofA Internal Production Team", { x: 0.5, y: 2.9, w: 4.0, h: 0.28, fontSize: 12, color: C.lightGray, fontFace: FONT, italic: true, margin: 0 });

  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 3.3, w: 3.0, h: 0.32, fill: { color: C.bofaBlue }, line: { color: C.bofaBlue, width: 0 } });
  s.addText("BOFA INTERNAL  ·  CONFIDENTIAL", { x: 0.5, y: 3.3, w: 3.0, h: 0.32, fontSize: 10, bold: true, color: C.white, align: "center", valign: "middle", fontFace: FONT, charSpacing: 1, margin: 0 });

  photoBox(s, 4.65, 0.35, 5.15, 4.35, "[PHOTO: BofA Corporate Center\nCharlotte, NC]");

  s.addShape(pres.shapes.LINE, { x: 0.5, y: 4.85, w: 4.0, h: 0, line: { color: C.ruleGray, width: 0.5 } });
  ccLogo(s, 0.5, 4.98);
  s.addShape(pres.shapes.LINE, { x: 2.1, y: 4.95, w: 0, h: 0.48, line: { color: C.ruleGray, width: 0.5 } });
  s.addText("IN PARTNERSHIP WITH TONGAL", { x: 2.3, y: 4.98, w: 3.2, h: 0.22, fontSize: 9.5, color: C.bodyGray, fontFace: FONT, margin: 0 });
  s.addText("June 25, 2026  ·  Charlotte, NC", { x: 2.3, y: 5.2, w: 3.2, h: 0.22, fontSize: 9.5, color: C.lightGray, fontFace: FONT, margin: 0 });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 2 — OVERVIEW & ROLE SPLIT
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "OVERVIEW — HOW THIS WORKS");
  hRule(s, 0.93);

  body(s,
    `This brief is for BofA's internal production team managing the Sharon Miller VO session at BofA Corporate Center on June 25, 2026. Creators Collab will be on-site for the event coverage portion of the day. The Sharon VO at Corporate Center is led by BofA's team.\n\nThis document gives your team everything needed to capture the Sharon VO correctly — the script, the questions, the camera and lighting spec, and the technical requirements for the footage to integrate cleanly into the final edit.`,
    0.5, 1.08, 7.4, 1.4
  );

  hRule(s, 2.65);

  s.addText("DIVISION OF RESPONSIBILITIES — JUNE 25", {
    x: 0.5, y: 2.78, w: 7.4, h: 0.28, fontSize: 9.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.5, margin: 0
  });

  const roles = [
    ["CREATORS COLLAB", "Event coverage — breakfast, roundtable, CEO interviews, Charlotte city b-roll. Multi-cam setup at event venue."],
    ["BofA INTERNAL TEAM", "Sharon Miller VO + pull-aside interview at BofA Corporate Center. Footage delivered to CC for post-production edit."],
    ["TONGAL", "Platform oversight, approvals coordination, final delivery review."],
  ];

  roles.forEach((r, i) => {
    const y = 3.14 + i * 0.68;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 2.2, h: 0.5, fill: { color: i === 1 ? C.bofaBlue : C.panelBlue }, line: { color: C.teal, width: 0.3 } });
    s.addText(r[0], { x: 0.5, y, w: 2.2, h: 0.5, fontSize: 9, bold: true, color: i === 1 ? C.white : C.teal, align: "center", valign: "middle", fontFace: FONT, margin: 0 });
    s.addText(r[1], { x: 2.85, y: y + 0.04, w: 5.05, h: 0.44, fontSize: 10.5, color: C.bodyGray, fontFace: FONT, valign: "middle", wrap: true, margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 3 — SHARON'S CORPORATE CENTER SCHEDULE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CORPORATE CENTER SCHEDULE — JUNE 25");
  hRule(s, 0.93);

  s.addText("BofA Corporate Center, Charlotte, NC  ·  Sharon arrives ~1:00PM from event venue", {
    x: 0.5, y: 1.0, w: 7.4, h: 0.22, fontSize: 9, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });

  const items = [
    ["LIGHTING SET",       "By 12:30PM",    "Build and test Sharon's lighting setup before she arrives. Kaya Comrie (CC DP) available for spec questions.", true],
    ["SHARON ARRIVES",     "~1:00PM",       "Hair touch-up available on-site if needed. Brief walkthrough of setup and script with Sharon.", true],
    ["VO SESSION",         "1:30 – 2:30PM", "Sharon records approved VO script. Read-throughs, multiple takes per beat. Two camera angles.", false],
    ["INTERVIEW",          "2:30 – 3:00PM", "Pre-approved interview questions (see slide 6). Same setup, same two angles.", false],
    ["DATA OFFLOAD",       "3:00PM",        "All footage backed up and confirmed before wrap. Format per CC post spec (see slide 7).", false],
    ["SHARON WRAPS",       "~3:00PM",       "Subject to change pending final Run of Show.", true],
  ];

  items.forEach((row, i) => {
    const y = 1.32 + i * 0.7;
    const isHead = row[3];
    s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 1.45, h: 0.52, fill: { color: isHead ? C.bofaBlue : C.panelBlue }, line: { color: C.bofaBlue, width: 0.3 } });
    s.addText(row[0], { x: 0.5, y, w: 1.45, h: 0.52, fontSize: 8, bold: true, color: isHead ? C.white : C.bofaBlue, align: "center", valign: "middle", fontFace: FONT, wrap: true, margin: 0 });
    s.addShape(pres.shapes.RECTANGLE, { x: 2.05, y: y + 0.1, w: 1.3, h: 0.3, fill: { color: C.panelBlue }, line: { color: C.teal, width: 0.3 } });
    s.addText(row[1], { x: 2.05, y: y + 0.1, w: 1.3, h: 0.3, fontSize: 8, color: C.tealDark, align: "center", valign: "middle", fontFace: FONT, margin: 0 });
    s.addText(row[2], { x: 3.5, y, w: 4.4, h: 0.52, fontSize: 10, color: C.bodyGray, fontFace: FONT, valign: "middle", wrap: true, margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 4 — VO SCRIPT (VOICE OVER SECTIONS)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "VO SCRIPT  //  VOICE OVER SECTIONS");
  s.addText("Sharon's narration over b-roll. Multiple takes encouraged — natural delivery preferred over verbatim.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26, fontSize: 9.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.24);

  s.addText("STATUS: IN DEVELOPMENT  ·  Final script requires BofA approval before June 25", {
    x: 0.5, y: 1.32, w: 7.4, h: 0.26, fontSize: 9.5, bold: true, color: C.warnYellow, fontFace: FONT, margin: 0
  });

  const voBeats = [
    ["OPENING  (VO)", "At Bank of America, we know that business owners are at the heart of communities all over the country. People who show up before anyone else and stay long after everyone leaves. Because at their core, entrepreneurs are visionaries. They know what's possible, and they need a partner who can help bring their dreams to life. That's the role Bank of America is honored to play. Because if you're building something that matters, we're in your corner. We have thirty-four hundred bankers who support more than four million businesses across the country. Each with their own story. Each with their own dream."],
    ["THE PROOF  (VO)", "We have all the resources of a large bank along with all the local knowledge that comes from living in your community. Helping businesses grow is at the heart of what we do. We're proud to provide industry-leading advice, connections, and tools. In every situation, we're committed to growing responsibly and sustainably — ensuring everything we do aligns to our purpose of helping people live better financial lives."],
  ];

  voBeats.forEach((b, i) => {
    const y = 1.72 + i * 1.7;
    sectionTag(s, b[0], 0.5, y);
    s.addText(b[1], { x: 2.3, y, w: 5.6, h: 1.55, fontSize: 10, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 4B — VO SCRIPT (ON CAMERA SECTIONS)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "VO SCRIPT  //  ON CAMERA SECTIONS");
  s.addText("Sharon speaks directly to camera. Composed, unhurried. These lines should feel like a conversation, not a performance.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26, fontSize: 9.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.24);

  const ocBeats = [
    ["PHILOSOPHY  (ON CAMERA)", "The philosophy at Bank of America is simple. People do business with people. When a business owner sits across from one of our bankers, our priority is to get to know you and your goals. We're your teammate."],
    ["COMMITMENT  (ON CAMERA)", "When you need capital to take the next step — we're here.\nWhen it's time to expand your business to different markets — we're here.\nWhen the business you built becomes the legacy you leave — we're here.\n\nAt Bank of America, we're on your corner, and we're in your corner. Every step of the way."],
  ];

  ocBeats.forEach((b, i) => {
    const y = 1.45 + i * 1.85;
    sectionTag(s, b[0], 0.5, y);
    s.addText(b[1], { x: 2.3, y, w: 5.6, h: 1.7, fontSize: 10.5, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
  });

  s.addText("Sharon's Voice Notes: conversational, not broadcast. Pauses are emphasis. If it sounds like a TV spot, it needs another pass.", {
    x: 0.5, y: 5.18, w: 7.4, h: 0.26, fontSize: 8.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });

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
// SLIDE 6 — CAMERA & LIGHTING SPEC (CRITICAL)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CAMERA & LIGHTING SPEC  //  CRITICAL");
  s.addText("Sharon has specific on-camera preferences. Please share this slide with your DP and lighting crew before shoot day.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26, fontSize: 9.5, bold: true, color: C.bofaRed, fontFace: FONT, margin: 0
  });
  hRule(s, 1.24);

  const specs = [
    { head: "OVERALL LOOK", body: "High-key, bright, editorial — NOT cinematic or moody. National TV interview or corporate editorial look. NOT a film look." },
    { head: "COLOR TEMPERATURE", body: "5600K–6500K (cool/daylight). No warm or tungsten gels. Sharon prefers cool undertones. Background reads clean white or cool neutral." },
    { head: "KEY LIGHT", body: "Large, soft source — 4x4 Kino Flo or large softbox. Slightly elevated, camera-adjacent. Wrap the light — no hard edge falloff." },
    { head: "FILL & SHADOWS", body: "Heavy fill — near 1:1 ratio. Zero shadows on Sharon's face. No Rembrandt. No side-lit drama. Flat and flattering is the goal." },
    { head: "BACKGROUND", body: "Light, clean, neutral. Bright interior or curated backdrop. Nothing busy or distracting behind her. No dark or moody settings." },
    { head: "COLOR GRADE", body: "Cool and restrained. No warm LUTs or high-contrast grades. Broadcast-adjacent. Cool/neutral skin tones. NOT saturated." },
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
// SLIDE 7 — EQUIPMENT & DELIVERY SPEC
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "EQUIPMENT & FOOTAGE DELIVERY SPEC");
  hRule(s, 0.93);

  const leftItems = [
    ["CAMERA / FORMAT", "4K resolution · 24fps · Log format preferred (S-Log3 or equivalent) for maximum post flexibility"],
    ["LENSES", "Preferred: DZO Vespid Prime Series\nAlternative: Sony G Master Prime Series\n35mm for wide/establishing · 85mm as primary for Sharon"],
    ["CAMERA ANGLES", "Two cameras required — primary (85mm, chest to head) and secondary (wider, 35mm, over shoulder or side angle)"],
    ["AUDIO", "Lav mic on Sharon + boom overhead for safety. Broadcast-quality. Monitor levels throughout session."],
  ];

  const rightItems = [
    ["FOOTAGE DELIVERY", "Raw files delivered to Creators Collab for post-production edit. Confirm delivery method with Gerard Littlejohn prior to shoot."],
    ["FILE FORMAT", "Camera original files — do not bake LUTs or apply color grades to deliverables. Provide clean Log files only."],
    ["BACKUP", "All footage backed up on-site before Sharon wraps. Two copies minimum."],
    ["QUESTIONS", "Contact Kaya Comrie (CC DP) for lighting/camera questions:\nkayacomrie92@gmail.com  ·  704.904.9237"],
  ];

  [[leftItems, 0.5], [rightItems, 4.1]].forEach(([items, x]) => {
    items.forEach((item, i) => {
      const y = 1.1 + i * 1.08;
      s.addText(item[0], { x, y, w: 3.38, h: 0.26, fontSize: 9.5, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.3, margin: 0 });
      s.addShape(pres.shapes.LINE, { x, y: y + 0.28, w: 3.38, h: 0, line: { color: C.teal, width: 0.5 } });
      s.addText(item[1], { x, y: y + 0.36, w: 3.38, h: 0.64, fontSize: 10, color: C.bodyGray, fontFace: FONT, valign: "top", wrap: true, margin: 0 });
    });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 8 — CONTACTS
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CONTACTS");
  hRule(s, 0.93);

  const cols = [
    {
      head: "CREATORS COLLAB — PRODUCTION",
      lines: [
        "GERARD LITTLEJOHN  |  EXEC PRODUCER",
        "704.773.9991", "gerard@creators-collab.com", "",
        "KAYA COMRIE  |  DP / LIGHTING LEAD",
        "704.904.9237", "kayacomrie92@gmail.com", "",
        "ERNIE PIERCE  |  DIRECTOR",
        "785.317.9713", "ernie@rosewoodmediahouse.com"
      ]
    },
    {
      head: "TONGAL — AGENCY",
      lines: [
        "SCOTT KILLINGER  |  VP PRODUCTION",
        "310.505.1599", "scottk@tongal.com", "",
        "CATHERINE CHIOCCHI  |  ASSOC. PRODUCER",
        "614.512.7162", "catherine@tongal.com"
      ]
    },
  ];

  const xPos = [0.5, 4.2];
  cols.forEach((col, i) => {
    const x = xPos[i];
    s.addText(col.head, { x, y: 1.08, w: 3.5, h: 0.45, fontSize: 8, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.3, margin: 0 });
    s.addShape(pres.shapes.LINE, { x, y: 1.56, w: 3.4, h: 0, line: { color: C.teal, width: 0.5 } });
    col.lines.forEach((ln, j) => {
      const isBold = ln.includes("|");
      const isEmail = ln.includes("@");
      const isEmpty = ln === "";
      if (!isEmpty) {
        s.addText(ln, { x, y: 1.66 + j * 0.3, w: 3.5, h: 0.28, fontSize: isBold ? 9 : 8.5, bold: isBold, color: isEmail ? C.tealDark : C.bodyGray, fontFace: FONT, margin: 0, wrap: true });
      }
    });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 10 — THANK YOU
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.darkBg };
  // Solid dark background — replace rectangle below with a full-bleed photo when available
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: PG_W, h: PG_H, fill: { color: C.darkBg }, line: { color: C.darkBg, width: 0 } });

  // Teal accent bar along left edge
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: PG_H, fill: { color: C.teal }, line: { color: C.teal, width: 0 } });

  s.addText("Thank you.", { x: 0.5, y: 1.1, w: 6, h: 1.2, fontSize: 48, bold: false, color: C.white, fontFace: FONT2, margin: 0 });
  s.addText("We appreciate the partnership and look forward to making something great together on June 25.", {
    x: 0.5, y: 2.5, w: 5.5, h: 0.6, fontSize: 13, color: C.teal, fontFace: FONT, italic: true, wrap: true, margin: 0
  });
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 3.28, w: 4.0, h: 0, line: { color: "3A5068", width: 0.5 } });
  s.addText([
    { text: "GERARD LITTLEJOHN  |  EXECUTIVE PRODUCER\n", options: { bold: true, breakLine: true } },
    { text: "gerard@creators-collab.com\n", options: { breakLine: true } },
    { text: "www.creators-collab.com", options: {} },
  ], { x: 0.5, y: 3.44, w: 5.5, h: 0.8, fontSize: 10, color: C.lightGray, fontFace: FONT, margin: 0 });
}

// ─────────────────────────────────────────────────────────────────────────────
pres.writeFile({ fileName: "/sessions/confident-gallant-feynman/mnt/outputs/CC_BofA_Internal_Brief.pptx" })
  .then(() => console.log("BofA Internal Brief done."))
  .catch(e => { console.error(e); process.exit(1); });
