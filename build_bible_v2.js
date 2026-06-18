// ─────────────────────────────────────────────────────────────────────────────
//  CC BofA Production Bible v2  —  Tongal "best in class" template
//  Matches: 44 Farms reference deck exactly (white bg, right panel, editorial)
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require('/sessions/confident-gallant-feynman/docx_work/node_modules/pptxgenjs');

// ── PALETTE ──────────────────────────────────────────────────────────────────
const C = {
  white:       "FFFFFF",
  offWhite:    "FAFAFA",
  panelBlue:   "E6F4F9",   // right-side wash panel (matches 44 Farms light blue)
  teal:        "7ECBE3",   // CC brand teal — replaces 44 Farms red for section labels
  tealDark:    "4BA8C5",   // slightly deeper teal for accent text
  green:       "71D897",   // CC brand green — used sparingly
  black:       "000000",
  titleGray:   "4A4A4A",   // slide titles
  bodyGray:    "555555",   // body text
  lightGray:   "888888",   // captions, page numbers
  ruleGray:    "CCCCCC",   // divider lines
  photoGray:   "D5E8EF",   // photo placeholder fill
  photoLabel:  "7ECBE3",   // photo placeholder text
  bofaBlue:    "012169",   // BofA brand blue (logo text)
  bofaRed:     "E31837",   // BofA brand red (flag stripes)
  headerLine:  "7ECBE3",   // underline on contact headers
};

const FONT  = "Calibri";
const FONT2 = "Calibri Light";
const PG_W  = 10;
const PG_H  = 5.625;

// ── HELPERS ──────────────────────────────────────────────────────────────────

// Soft right panel (the blue wash on every content slide)
function rightPanel(s) {
  s.addShape(pres.shapes.RECTANGLE, {
    x: 8.1, y: 0, w: 1.9, h: PG_H,
    fill: { color: C.panelBlue }, line: { color: C.panelBlue, width: 0 }
  });
}

// Page number centered at bottom
function pageNum(s, n) {
  s.addText(String(n), {
    x: 0, y: PG_H - 0.28, w: PG_W, h: 0.22,
    fontSize: 9, color: C.lightGray, align: "center", fontFace: FONT, margin: 0
  });
}

// Slide title — thin, gray, like 44 Farms
function slideTitle(s, title, y) {
  y = y || 0.38;
  s.addText(title, {
    x: 0.5, y, w: 7.4, h: 0.5,
    fontSize: 22, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false
  });
}

// Body text
function body(s, text, x, y, w, h, opts) {
  opts = opts || {};
  s.addText(text, Object.assign({
    x, y, w, h,
    fontSize: 11, color: C.bodyGray, fontFace: FONT,
    valign: "top", wrap: true, margin: 0
  }, opts));
}

// Thin horizontal rule
function hRule(s, y) {
  s.addShape(pres.shapes.LINE, {
    x: 0.5, y, w: 7.4, h: 0,
    line: { color: C.ruleGray, width: 0.5 }
  });
}

// Photo placeholder box
function photoBox(s, x, y, w, h, label) {
  s.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: C.photoGray }, line: { color: C.teal, width: 0.5 }
  });
  s.addText(label || "[PHOTO PLACEHOLDER]", {
    x, y, w, h,
    fontSize: 9, color: C.photoLabel, align: "center", valign: "middle",
    italic: true, fontFace: FONT, margin: 4
  });
}

// Section divider A: white bg, huge teal spaced text top-left + photo right
function sectionDivA(pres, label, photoLabel) {
  let s = pres.addSlide();
  s.background = { color: C.white };
  // Big spaced section label
  s.addText(label, {
    x: 0.45, y: 0.5, w: 6, h: 1.5,
    fontSize: 78, bold: true, color: C.teal,
    charSpacing: 8, fontFace: "Arial", margin: 0
  });
  // Photo right side
  photoBox(s, 4.1, 0.45, 5.7, 4.5, photoLabel || "[PHOTO]");
  return s;
}

// Section divider B: dark placeholder fill, section word bottom-right white
function sectionDivB(pres, label) {
  let s = pres.addSlide();
  s.background = { color: "1A2A35" };
  // Simulated full-bleed dark scene (placeholder)
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: PG_W, h: PG_H,
    fill: { color: "1A2A35" }, line: { color: "1A2A35", width: 0 }
  });
  // Subtle gradient feel with a lighter overlay
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 3.5, w: PG_W, h: 2.125,
    fill: { color: C.black, transparency: 40 }, line: { color: C.black, width: 0 }
  });
  s.addText("[FULL-BLEED HERO PHOTO]", {
    x: 0, y: 0, w: PG_W, h: PG_H,
    fontSize: 11, color: "4A6A7A", align: "center", valign: "middle",
    italic: true, fontFace: FONT, margin: 0
  });
  // Section label bottom-right
  s.addText(label, {
    x: 5.5, y: 4.95, w: 4.3, h: 0.5,
    fontSize: 18, color: C.white, align: "right",
    charSpacing: 6, fontFace: FONT2, bold: false, margin: 0
  });
  return s;
}

// BofA logo block (text-based approximation)
function bofaLogo(s, x, y) {
  s.addText("BANK OF AMERICA", {
    x, y, w: 2.5, h: 0.3,
    fontSize: 13, bold: true, color: C.bofaBlue, fontFace: "Arial", margin: 0
  });
  // Flag stripes (3 red lines)
  [0, 0.07, 0.14].forEach((dy, i) => {
    s.addShape(pres.shapes.RECTANGLE, {
      x: x + 2.55, y: y + 0.03 + dy, w: 0.32, h: 0.05,
      fill: { color: [C.bofaRed, C.white, C.bofaBlue][i] },
      line: { color: [C.bofaRed, C.white, C.bofaBlue][i], width: 0 }
    });
  });
}

// CC logo wordmark
function ccLogo(s, x, y) {
  s.addText("CREATORS", {
    x, y, w: 1.4, h: 0.22,
    fontSize: 11, bold: true, color: C.black, fontFace: "Arial",
    charSpacing: 1, margin: 0
  });
  s.addText("COLLAB", {
    x, y: y + 0.2, w: 1.4, h: 0.22,
    fontSize: 11, color: C.teal, fontFace: "Arial",
    charSpacing: 1, margin: 0
  });
}

// ── BUILD ────────────────────────────────────────────────────────────────────
let pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'Creators Collab';
pres.title = 'Charlotte Business Banking Growth Tour — Production Book';
let pg = 1;

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 1 — COVER
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };

  // BofA logo top-left
  bofaLogo(s, 0.5, 0.45);

  // Project title (large, gray, two lines like 44 Farms)
  s.addText("Charlotte Business Banking", {
    x: 0.5, y: 1.3, w: 4.2, h: 0.72,
    fontSize: 40, color: C.titleGray, fontFace: FONT2, margin: 0, bold: false
  });
  s.addText("Growth Tour", {
    x: 0.5, y: 1.98, w: 4.2, h: 0.72,
    fontSize: 40, bold: true, color: C.titleGray, fontFace: FONT2, margin: 0
  });

  // Director
  s.addText("DIRECTOR  |  Gerard Littlejohn & Ernie Pierce", {
    x: 0.5, y: 2.85, w: 4.2, h: 0.3,
    fontSize: 13, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });

  // Hero photo placeholder (right side, like 44 Farms)
  photoBox(s, 4.65, 0.35, 5.15, 4.35, "[HERO PHOTO\nCharlotte, NC / Event Venue]");

  // Bottom strip — CC logo + version
  s.addShape(pres.shapes.LINE, {
    x: 0.5, y: 4.85, w: 4.0, h: 0,
    line: { color: C.ruleGray, width: 0.5 }
  });
  ccLogo(s, 0.5, 4.98);
  // Vertical divider
  s.addShape(pres.shapes.LINE, {
    x: 2.1, y: 4.95, w: 0, h: 0.48,
    line: { color: C.ruleGray, width: 0.5 }
  });
  s.addText("PRODUCTION BOOK V1", {
    x: 2.3, y: 4.98, w: 3.0, h: 0.22,
    fontSize: 9.5, color: C.bodyGray, fontFace: FONT, margin: 0
  });
  s.addText("Last Edited  |  June 2026", {
    x: 2.3, y: 5.2, w: 3.0, h: 0.22,
    fontSize: 9.5, color: C.lightGray, fontFace: FONT, margin: 0
  });
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 2 — TABLE OF CONTENTS
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);

  s.addText("TABLE OF CONTENTS", {
    x: 0.5, y: 0.42, w: 7.5, h: 0.62,
    fontSize: 30, color: C.titleGray, fontFace: FONT2, align: "center", margin: 0
  });

  // Left column
  const items1 = [
    ["Contact Info", "3"],
    ["Calendar", "4"],
    ["Deliverables", "5"],
  ];
  items1.forEach((it, i) => {
    s.addText(`${it[0]}`, { x: 0.9, y: 1.38 + i * 0.38, w: 2.8, h: 0.35, fontSize: 13, color: C.bodyGray, fontFace: FONT, margin: 0 });
    s.addText(it[1], { x: 3.6, y: 1.38 + i * 0.35, w: 0.5, h: 0.35, fontSize: 13, color: C.bodyGray, fontFace: FONT, align: "right", margin: 0 });
  });

  // CREATIVE section
  s.addText("CREATIVE", { x: 0.9, y: 2.55, w: 3.5, h: 0.38, fontSize: 16, bold: true, italic: true, color: C.teal, fontFace: FONT, margin: 0 });
  const creativeItems = [["Approach & Tone", "7"], ["Structure", "8"], ["Cinematography", "9"], ["Story Outline", "10–11"], ["Shot List", "12–13"]];
  creativeItems.forEach((it, i) => {
    s.addText(it[0], { x: 0.9, y: 3.0 + i * 0.32, w: 2.8, h: 0.3, fontSize: 12, color: C.bodyGray, fontFace: FONT, margin: 0 });
    s.addText(it[1], { x: 3.6, y: 3.0 + i * 0.32, w: 0.5, h: 0.3, fontSize: 12, color: C.bodyGray, fontFace: FONT, align: "right", margin: 0 });
  });

  // Right column — INTERVIEWS
  s.addText("INTERVIEWS", { x: 4.5, y: 2.55, w: 3.5, h: 0.38, fontSize: 16, bold: true, italic: true, color: C.teal, fontFace: FONT, margin: 0 });
  const intItems = [["Interview Style", "15"], ["Sharon Miller", "16"], ["VO Script", "17"]];
  intItems.forEach((it, i) => {
    s.addText(it[0], { x: 4.5, y: 3.0 + i * 0.32, w: 2.8, h: 0.3, fontSize: 12, color: C.bodyGray, fontFace: FONT, margin: 0 });
    s.addText(it[1], { x: 7.3, y: 3.0 + i * 0.32, w: 0.5, h: 0.3, fontSize: 12, color: C.bodyGray, fontFace: FONT, align: "right", margin: 0 });
  });

  // PRODUCTION
  s.addText("PRODUCTION", { x: 4.5, y: 4.05, w: 3.5, h: 0.38, fontSize: 16, bold: true, italic: true, color: C.teal, fontFace: FONT, margin: 0 });
  const prodItems = [["Shooting Schedule", "19"], ["Cast / Characters", "20"], ["Location", "21"], ["Crew", "22"]];
  prodItems.forEach((it, i) => {
    s.addText(it[0], { x: 4.5, y: 4.48 + i * 0.28, w: 2.8, h: 0.26, fontSize: 12, color: C.bodyGray, fontFace: FONT, margin: 0 });
    s.addText(it[1], { x: 7.3, y: 4.48 + i * 0.28, w: 0.5, h: 0.26, fontSize: 12, color: C.bodyGray, fontFace: FONT, align: "right", margin: 0 });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 3 — CONTACT INFO
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CONTACT INFO");
  hRule(s, 0.93);

  const cols = [
    {
      head: "MAIN SUBJECT — BofA EXECUTIVE",
      lines: ["SHARON MILLER  |  PRESIDENT", "BUSINESS BANKING", "Bank of America", "sharon.miller@bofa.com"]
    },
    {
      head: "CLIENT — BANK OF AMERICA",
      lines: ["TAM NGO  |  SVP", "BUSINESS BANKING MARKETING", "tam.ngo@bofa.com", "", "EDDY REMY  |  SVP MARKETING DIR.", "eddy.remy@bofa.com"]
    },
    {
      head: "AGENCY — TONGAL",
      lines: ["SCOTT KILLINGER  |  VP PRODUCTION", "310.505.1599", "scottk@tongal.com", "", "CATHERINE CHIOCCHI  |  ASSOC. PRODUCER", "catherine@tongal.com"]
    },
    {
      head: "PRODUCTION — CREATORS COLLAB",
      lines: ["GERARD LITTLEJOHN  |  EXEC PRODUCER", "gerard@creators-collab.com", "", "ERNIE PIERCE  |  DIRECTOR / PRODUCER", "ernie@creators-collab.com"]
    },
  ];

  const colX = [0.5, 2.5, 4.9, 6.85];
  cols.forEach((col, i) => {
    const x = colX[i];
    // Header
    s.addText(col.head, {
      x, y: 1.08, w: 1.95, h: 0.45,
      fontSize: 7.5, bold: true, color: C.teal, fontFace: FONT,
      charSpacing: 0.3, margin: 0, wrap: true
    });
    // Underline
    s.addShape(pres.shapes.LINE, {
      x, y: 1.55, w: 1.8, h: 0,
      line: { color: C.teal, width: 0.5 }
    });
    col.lines.forEach((ln, j) => {
      const isBold = j === 0;
      const isEmail = ln.includes("@");
      s.addText(ln, {
        x, y: 1.65 + j * 0.3, w: 1.95, h: 0.28,
        fontSize: isBold ? 9 : 8.5, bold: isBold,
        color: isEmail ? C.tealDark : C.bodyGray,
        fontFace: FONT, margin: 0, wrap: true
      });
    });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 4 — CALENDAR
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CALENDAR");
  hRule(s, 0.93);

  const phases = [
    { label: "Pre-Production", dates: "Now – June 24, 2026", items: ["Script co-development with BofA / Tongal", "Shot list approval from BofA", "Release forms prep (Talent, Location, Music)", "Run of Show from Tongal/BofA", "Sharon Miller lighting setup plan confirmed", "Gear finalized — Sony FX6 ×2, DJI Transmission, lens kit"] },
    { label: "Production", dates: "June 25, 2026  ·  Charlotte, NC", items: ["Event venue (TBD — confirmed June 15)", "Roundtable / Breakfast b-roll coverage", "Sharon Miller interview + VO at BofA Corporate Center", "City of Charlotte b-roll"] },
    { label: "Post-Production", dates: "July – August 2026", items: ["Rough cut → BofA internal review", "Revision rounds per Tongal platform", "Closed captions (SRT + VTT)", "ADA transcripts (BofA Word template)"] },
    { label: "Delivery", dates: "TBD — Per Tongal deadline", items: ["All 8 deliverables uploaded to Tongal platform", "10 thumbnails, transcripts, SRT/VTT/ADA", "Final approvals from BofA / Sharon Miller"] },
  ];

  phases.forEach((ph, i) => {
    const x = 0.5 + i * 1.9;
    // Phase header box
    s.addShape(pres.shapes.RECTANGLE, {
      x, y: 1.05, w: 1.75, h: 0.38,
      fill: { color: i === 1 ? C.teal : "EEF7FB" },
      line: { color: C.teal, width: 0.5 }
    });
    s.addText(ph.label, {
      x, y: 1.05, w: 1.75, h: 0.38,
      fontSize: 9.5, bold: true, color: i === 1 ? C.black : C.teal,
      align: "center", valign: "middle", fontFace: FONT, margin: 0
    });
    s.addText(ph.dates, {
      x, y: 1.48, w: 1.75, h: 0.3,
      fontSize: 8, color: C.lightGray, align: "center", italic: true, fontFace: FONT, margin: 0
    });
    ph.items.forEach((it, j) => {
      s.addText(`•  ${it}`, {
        x, y: 1.85 + j * 0.38, w: 1.75, h: 0.36,
        fontSize: 8.5, color: C.bodyGray, fontFace: FONT, margin: 0, wrap: true
      });
    });
    // Connector arrow between phases
    if (i < 3) {
      s.addShape(pres.shapes.LINE, {
        x: x + 1.75, y: 1.24, w: 0.15, h: 0,
        line: { color: C.teal, width: 1 }
      });
    }
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 5 — DELIVERABLES
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "DELIVERABLES — per market (Charlotte · Chicago · National)");
  hRule(s, 0.93);

  const delivs = [
    {
      title: "HERO (2:00)",
      body: "Driven by the business owner story and Sharon Miller's VO — capturing the spirit of the Growth Tour event and BofA's investment in local business communities. (16x9 only)"
    },
    {
      title: "CUTDOWN (:60)",
      body: "2–3 key sound bites from the hero, paired with strong event b-roll. Each market gets its own :60. (16x9 · 9x16 · 1x1)"
    },
    {
      title: "CUTDOWN (:30)",
      body: "1–2 punchy sound bites, social-first design. Sharon Miller included where it fits. (16x9 · 9x16 · 1x1)"
    },
    {
      title: "CUTDOWN (:06)",
      body: "Single powerful moment — one sound bite + micro montage + VO portrait. Sharon Miller not included. (16x9 · 9x16 · 1x1)"
    },
  ];

  delivs.forEach((d, i) => {
    const y = 1.1 + i * 0.95;
    s.addText(d.title, {
      x: 0.5, y, w: 1.5, h: 0.3,
      fontSize: 11, bold: true, color: C.titleGray, fontFace: FONT, margin: 0
    });
    s.addText(d.body, {
      x: 0.5, y: y + 0.32, w: 7.4, h: 0.55,
      fontSize: 11, color: C.bodyGray, fontFace: FONT, margin: 0, wrap: true
    });
    if (i < 3) hRule(s, y + 0.9);
  });

  // Additional deliverables note
  s.addText([
    { text: "Also included per video:  ", options: { bold: true, color: C.bodyGray } },
    { text: "Closed Caption Files (SRT + VTT)  ·  10 Thumbnail images from footage  ·  ADA Transcripts per interview (BofA Word template)", options: { color: C.bodyGray } }
  ], { x: 0.5, y: 4.9, w: 7.4, h: 0.3, fontSize: 10, fontFace: FONT, margin: 0 });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SECTION DIVIDER — CREATIVE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = sectionDivA(pres, "CREATIVE", "[HERO IMAGE\nCharlotte City / Event Venue]");
  pg++;
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 7 — APPROACH & TONE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "APPROACH & TONE");
  hRule(s, 0.93);

  s.addText("The People Behind the Progress", {
    x: 0.5, y: 1.05, w: 4.2, h: 0.35,
    fontSize: 14, bold: true, color: C.titleGray, fontFace: FONT, margin: 0
  });

  const bodyText = `Our approach embraces an authentic, elevated style — aligned with the tone and quality of Bank of America's previous Business Banking story videos.

We aim to showcase the inspiring stories of Charlotte's business community, highlighting the tangible impact of BofA's Growth Tour and its presence in local markets. With Bank of America's Sharon Miller as the voice and anchor, this video will demonstrate how a people-first mindset creates meaningful, lasting partnerships.

The hero video is not about banking. It's about belief — in people, in communities, in the idea that showing up in someone's corner changes what's possible.

This is their city. This is their moment.`;

  body(s, bodyText, 0.5, 1.45, 4.2, 3.0);

  // Accent tone phrase
  s.addText("Energetic. Dynamic. Informative. Authentic. Inspiring.", {
    x: 0.5, y: 4.55, w: 4.2, h: 0.35,
    fontSize: 12, color: C.teal, bold: true, fontFace: FONT, italic: true, margin: 0
  });

  // Photo placeholder right
  photoBox(s, 4.8, 1.05, 3.1, 3.8, "[PHOTO\nSocial event energy\nor Charlotte skyline]");

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 8 — STRUCTURE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "STRUCTURE");
  s.addText("Three cinematic acts, four script sections. Sharon Miller's VO and on-camera interview are the editorial spine — every visual beat supports what she says.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.3,
    fontSize: 11, color: C.bodyGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.25);

  const acts = [
    {
      label: "ACT I  ·  0:00 – 0:25  ·  THE IDEA  ·  Sharon VO",
      title: "The people who build this country.",
      body: "Charlotte b-roll opens the film. The city. The businesses. The people at work. Title card: 'The People Behind The Progress.' Sharon's VO establishes the premise: business owners are visionaries. They show up before anyone else. They need a partner who believes what they believe. The energy is purposeful. We are here."
    },
    {
      label: "ACT II  ·  0:25 – 1:05  ·  THE TOUR  ·  Sharon ON CAMERA",
      title: "People do business with people.",
      body: "The Growth Tour event is underway. Sharon is in the room, not above it. Her on-camera moment delivers BofA's core philosophy: knowing the business owner's story, goals, and ambitions before anything else. 'We're your teammate.' One camera for the room's energy, one close for the conviction in her eyes."
    },
    {
      label: "ACT III  ·  1:05 – 2:00  ·  THE PROOF + THE COMMITMENT  ·  Sharon VO + ON CAMERA",
      title: "The resources. The record. The declaration.",
      body: "Sharon's VO lays out the proof — the full resources of a large bank, the local knowledge of someone in the community, and the record to back it up: #1 Small Business Lender, 18 consecutive quarters. Then, on camera, the commitment: 'When you need capital — we're here. When it's time to expand — we're here. When it becomes the legacy you leave — we're here.' Close on Charlotte. BofA end card."
    },
  ];

  acts.forEach((a, i) => {
    const y = 1.38 + i * 1.3;
    s.addText(a.label, {
      x: 0.5, y, w: 7.4, h: 0.22,
      fontSize: 8.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.3, margin: 0
    });
    s.addText(a.title, {
      x: 0.5, y: y + 0.23, w: 7.4, h: 0.3,
      fontSize: 13, bold: true, color: C.titleGray, fontFace: FONT, margin: 0
    });
    body(s, a.body, 0.5, y + 0.55, 7.4, 0.65);
    if (i < 2) hRule(s, y + 1.22);
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 9 — CINEMATOGRAPHY & STYLE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CINEMATOGRAPHY & STYLE");
  hRule(s, 0.93);

  body(s,
    `Drawing inspiration from authentic, elevated corporate storytelling — the visual style of this video aims to present Charlotte and the Growth Tour event as a character in themselves. Present, purposeful, and alive.

We'll emphasize clean composition and thoughtful framing, using cool, bright natural light and a camera that's often in motion — sometimes smooth and graceful, other times nimble and kinetic, depending on the emotion and pace of the scene.

Authenticity and connection to the business owners, as well as Bank of America's Sharon Miller, will be captured in both the event space and at BofA Corporate Center Charlotte.

The heart of the film will be the Growth Tour breakfast and roundtable — showcasing BofA's direct investment in these communities. The result will be a dynamic blend of real, relatable moments and clean, visually polished corporate imagery.`,
    0.5, 1.05, 4.2, 3.6
  );

  s.addText("Cool. Clean. Bright. Editorial. Corporate at its best.", {
    x: 0.5, y: 4.72, w: 4.2, h: 0.3,
    fontSize: 12, color: C.teal, bold: true, fontFace: FONT, italic: true, margin: 0
  });

  // Stacked photos right
  [[1.05, "[PHOTO: Charlotte skyline / golden hour]"], [2.82, "[PHOTO: Event room energy / roundtable]"], [4.6, "[PHOTO: Sharon Miller at BofA Corporate Center]"]]
    .forEach(([y, label]) => {
      photoBox(s, 4.8, y, 3.1, 1.62, label);
    });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 10 — STORY OUTLINE (Acts I & II)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "EDITING + STORY OUTLINE — HERO VIDEO");
  hRule(s, 0.93);

  s.addText("ACT I — THE IDEA  (0:00 – 0:25)  ·  Sharon VO", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.28,
    fontSize: 10, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  body(s,
    `Charlotte b-roll opens the film. The city, the businesses, the people already at work. Title card: "The People Behind The Progress."

Sharon's VO begins immediately — not with a bank's pitch, but with belief: "At Bank of America, we know that business owners are at the heart of communities all over the country. People who show up before anyone else and stay long after everyone leaves. Because at their core, entrepreneurs are visionaries. They need a partner who can help bring their dreams to life."`,
    0.5, 1.4, 7.4, 1.25
  );

  hRule(s, 2.72);

  s.addText("ACT II — THE TOUR  (0:25 – 1:05)  ·  Sharon ON CAMERA", {
    x: 0.5, y: 2.84, w: 7.4, h: 0.28,
    fontSize: 10, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  body(s,
    `The Growth Tour event is underway. The breakfast. The roundtable. One camera for the energy of the room, one close for the conviction on Sharon's face.

Sharon Miller is not above the room. She is in it — listening, engaging, present. Her on-camera interview delivers BofA's core philosophy: "The philosophy at Bank of America is simple. People do business with people. When a business owner sits across from one of our bankers, our priority is to get to know you and your goals. We're your teammate."

BofA's role is shown, not told.`,
    0.5, 3.14, 7.4, 1.85
  );

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 11 — STORY OUTLINE (Act III)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "EDITING + STORY OUTLINE (CONT.)");
  hRule(s, 0.93);

  s.addText("ACT III — THE PROOF  (1:05 – 1:30)  ·  Sharon VO", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.28,
    fontSize: 10, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  body(s,
    `B-roll across both markets — Charlotte and Chicago. Sharon's VO establishes the scale and the depth behind the relationship: "We have all the resources of a large bank along with all the local knowledge that comes from living in your community. Helping businesses grow is at the heart of what we do."

Lower third: #1 Small Business Lender — 18 Consecutive Quarters (FDIC). The record backs the claim.`,
    0.5, 1.4, 7.4, 1.12
  );

  hRule(s, 2.58);

  s.addText("ACT III — THE COMMITMENT  (1:30 – 2:00)  ·  Sharon ON CAMERA", {
    x: 0.5, y: 2.70, w: 7.4, h: 0.28,
    fontSize: 10, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  body(s,
    `Sharon at BofA Corporate Center — composed, direct, no hedging. Shot clean and high-key. She delivers three declarative commitments: capital, expansion, legacy. Each one lands as a promise, not a pitch.

"At Bank of America, we're on your corner, and we're in your corner. Every step of the way."

Return to Charlotte b-roll. Bank of America logo. "What would you like the power to do?®" End card.`,
    0.5, 3.02, 7.4, 1.55
  );

  // Sharon Miller speaks note
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.65, w: 7.4, h: 0.6,
    fill: { color: C.panelBlue }, line: { color: C.teal, width: 0.5 }
  });
  s.addText("SHARON MILLER ON CAMERA — Pull-aside interview at BofA Corporate Center. Cool high-key lighting. Two camera angles. VO script WIP — pending client approval.", {
    x: 0.65, y: 4.65, w: 7.1, h: 0.6, fontSize: 10.5, fontFace: FONT, valign: "middle", color: C.bodyGray, margin: 4,
    inlineFormatting: [{ text: "SHARON MILLER ON CAMERA — ", bold: true, color: C.teal }]
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 12 — SHOT LIST (Day 1 - Charlotte Event)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  slideTitle(s, "SHOT LIST");
  s.addText("B-roll will be a mix of standard frame-rate and slow-motion shots. No audio on b-roll.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26,
    fontSize: 10, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.22);

  // Vertical divider
  s.addShape(pres.shapes.LINE, {
    x: 5.55, y: 1.25, w: 0, h: 4.1,
    line: { color: C.ruleGray, width: 0.5 }
  });

  // Shot list text
  const groups = [
    {
      head: "JUNE 25, 2026  —  CHARLOTTE, NC",
      sub: null,
      items: []
    },
    {
      head: "EVENT VENUE  —  CHARLOTTE (TBD)",
      sub: "Address confirmed via June 15 kickoff call",
      items: [
        { bold: "SHARON MILLER INTERVIEW", text: null },
        { bold: null, text: "• Two cameras for two angles — 85mm / Sony A+B" },
        { bold: null, text: "• Cool high-key lighting (see lighting spec)" },
        { bold: null, text: "• Portrait cutaways. No shadows on face." },
        { bold: "ROUNDTABLE COVERAGE", text: null },
        { bold: null, text: "• Multi-cam: wide room energy + close intimate moments" },
        { bold: null, text: "• Lav mic 6–8 participants" },
        { bold: "EVENT B-ROLL", text: null },
        { bold: null, text: "• Arrival moments, handshakes, room energy" },
        { bold: null, text: "• Directed connection moments — exec + business owners" },
      ]
    },
    {
      head: "CHARLOTTE CITY  —  EXTERIOR",
      sub: "Opportunistic / morning",
      items: [
        { bold: null, text: "• Business owner opening their shop" },
        { bold: null, text: "• Charlotte skyline — city as character" },
        { bold: null, text: "• Street-level business district b-roll" },
      ]
    },
    {
      head: "BofA CORPORATE CENTER  —  CHARLOTTE",
      sub: "Afternoon / Sharon Miller VO",
      items: [
        { bold: "SHARON MILLER PULL-ASIDE", text: null },
        { bold: null, text: "• VO recording — BofA-approved script" },
        { bold: null, text: "• Seated, composed, cool high-key setup" },
        { bold: "B-ROLL", text: null },
        { bold: null, text: "• Corporate Center exterior, brand signage" },
      ]
    },
  ];

  let textY = 1.32;
  groups.forEach((g) => {
    if (g.head) {
      s.addText(g.head, {
        x: 0.5, y: textY, w: 4.85, h: 0.24,
        fontSize: 9.5, bold: true, color: C.titleGray, fontFace: FONT,
        charSpacing: 0.3, margin: 0
      });
      textY += 0.24;
    }
    if (g.sub) {
      s.addText(g.sub, {
        x: 0.5, y: textY, w: 4.85, h: 0.2,
        fontSize: 8.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
      });
      textY += 0.21;
    }
    g.items.forEach((it) => {
      if (it.bold) {
        s.addText(it.bold, {
          x: 0.5, y: textY, w: 4.85, h: 0.22,
          fontSize: 9.5, bold: true, italic: true, color: C.bodyGray, fontFace: FONT, margin: 0
        });
        textY += 0.23;
      } else {
        s.addText(it.text, {
          x: 0.5, y: textY, w: 4.85, h: 0.2,
          fontSize: 9, color: C.bodyGray, fontFace: FONT, margin: 0
        });
        textY += 0.21;
      }
    });
    textY += 0.08;
  });

  // Photo strip right
  const photoStripY = [1.28, 2.42, 3.56];
  const photoLabels = [
    "[PHOTO: Charlotte event\nroundtable energy]",
    "[PHOTO: Sharon Miller\ninterview setup]",
    "[PHOTO: Charlotte\ncity b-roll]"
  ];
  photoStripY.forEach((y, i) => {
    photoBox(s, 5.7, y, 2.2, 1.0, photoLabels[i]);
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 13 — SHOT LIST (Cont.)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  slideTitle(s, "SHOT LIST (CONT.)");
  s.addText("B-roll will be a mix of standard frame-rate and slow-motion shots. No audio on b-roll.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26,
    fontSize: 10, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.22);

  s.addShape(pres.shapes.LINE, {
    x: 5.55, y: 1.25, w: 0, h: 4.1,
    line: { color: C.ruleGray, width: 0.5 }
  });

  // Optional / TBD shots
  const optItems = [
    { head: "— OPTIONAL / TO CONFIRM VIA RUN OF SHOW —", sub: null },
    { head: "BUSINESS OWNER INTERVIEW SUBJECTS", sub: "To be identified via BofA / Tongal Run of Show" },
    { bold: null, text: "• Composed, DP-lit portrait-style" },
    { bold: null, text: "• Each subject separately — confident, on-camera" },
    { bold: null, text: "• Names / titles approved by BofA before shoot" },
    { head: "BUSINESS OWNER B-ROLL", sub: "At event or potentially at their location (TBD)" },
    { bold: null, text: "• Directed 'at work' moments, not candid" },
    { bold: null, text: "• Location release required for any non-event location" },
    { head: "BofA BRAND B-ROLL", sub: null },
    { bold: null, text: "• Mobile banking app on screen (directed)" },
    { bold: null, text: "• BofA signage, materials — per BofA brand guidelines" },
  ];

  let textY = 1.32;
  optItems.forEach((it) => {
    if (it.head) {
      s.addText(it.head, {
        x: 0.5, y: textY, w: 4.85, h: 0.24,
        fontSize: 9.5, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.3, margin: 0
      });
      textY += 0.26;
    }
    if (it.sub) {
      s.addText(it.sub, {
        x: 0.5, y: textY, w: 4.85, h: 0.2,
        fontSize: 8.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
      });
      textY += 0.22;
    }
    if (it.text) {
      s.addText(it.text, {
        x: 0.5, y: textY, w: 4.85, h: 0.2,
        fontSize: 9, color: C.bodyGray, fontFace: FONT, margin: 0
      });
      textY += 0.22;
    }
  });

  // Note at bottom
  s.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: 4.88, w: 4.85, h: 0.35,
    fill: { color: C.panelBlue }, line: { color: C.teal, width: 0.5 }
  });
  s.addText("Note: All identifiable talent require Tongal-approved Talent, Location, and Music Releases before footage can be used.", {
    x: 0.6, y: 4.88, w: 4.65, h: 0.35,
    fontSize: 8.5, color: C.bodyGray, fontFace: FONT, valign: "middle", margin: 2
  });

  // Photo strip
  [[1.28, "[PHOTO: Business owner\ninterview setup]"], [2.52, "[PHOTO: BofA brand\nb-roll detail]"], [3.76, "[PHOTO: Crew setup\nat Corporate Center]"]]
    .forEach(([y, label]) => {
      photoBox(s, 5.7, y, 2.2, 1.0, label);
    });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SECTION DIVIDER — INTERVIEWS
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  s.addText("INTERVIEWS", {
    x: 0.45, y: 0.5, w: 7, h: 1.5,
    fontSize: 78, bold: true, color: C.teal,
    charSpacing: 5, fontFace: "Arial", margin: 0
  });
  photoBox(s, 4.1, 0.45, 5.7, 4.5, "[PHOTO: Sharon Miller\nor interview setup]");
  pg++;
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 15 — INTERVIEW STYLE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "INTERVIEW STYLE");
  hRule(s, 0.93);

  s.addText("Authentic. Composed. Purposeful. Engaging.", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.35,
    fontSize: 16, bold: true, color: C.teal, fontFace: FONT, italic: true, margin: 0
  });

  body(s,
    `Our goal is to capture the natural authority and warmth that Sharon Miller brings to every room — and let that speak for itself.

By asking thoughtful questions and creating the right environment, we let Sharon's leadership and genuine connection to Bank of America's mission come through naturally. Her alignment with BofA's values — people-first, innovative, relationship-driven — will be the throughline of the film.

For Sharon specifically: the interview setup is critical. Cool, high-key lighting. Clean background. No cinematic drama. She should feel as good on camera as she does in the boardroom. We're building toward that from day one.

Business owner subjects will be captured with the same care — composed, DP-lit portrait style. Confidently telling their stories, not performing them.`,
    0.5, 1.5, 4.2, 3.2
  );

  photoBox(s, 4.8, 1.05, 3.1, 3.8, "[PHOTO: Interview\nsetup / lighting test]");

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 16 — SHARON MILLER INTERVIEW QUESTIONS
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
    "How does Bank of America show up differently for small and mid-size businesses — what's the real commitment here?",
    "What specific resources does BofA offer to help businesses grow from startup through scale?",
    "Beyond products — what does a truly relationship-driven banking partnership look like?",
    "Why Charlotte? Why this community, this moment?",
    "These business owners have a people-first way of operating — how does that mirror Bank of America's approach?",
    "What does success look like for Bank of America at the end of this Growth Tour?",
    "What's Bank of America's purpose? What is its 'blue sky'?",
  ];

  qs.forEach((q, i) => {
    s.addText(`${i + 1}.  ${q}`, {
      x: 0.5, y: 1.1 + i * 0.39, w: 7.45, h: 0.38,
      fontSize: 10.5, color: C.bodyGray, fontFace: FONT, margin: 0, wrap: true
    });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 17 — STORY-IN-VOICE / VO SCRIPT (APPROVED WIP — GOING TO CLIENT)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "STORY-IN-VOICE SCRIPT  //  SHARON MILLER VO");
  s.addText("Sharon may follow this closely or express these ideas in her own words — natural delivery is preferred. Final VO script subject to BofA approval.", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.28,
    fontSize: 9.5, color: C.lightGray, fontFace: FONT, italic: true, margin: 0, wrap: true
  });
  hRule(s, 1.24);

  // Status badge
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.32, w: 2.6, h: 0.26, fill: { color: C.teal }, line: { color: C.teal, width: 0 } });
  s.addText("WIP — GOING TO CLIENT FOR APPROVAL", { x: 0.5, y: 1.32, w: 2.6, h: 0.26, fontSize: 8, bold: true, color: C.white, align: "center", valign: "middle", fontFace: FONT, charSpacing: 0.3, margin: 0 });

  // ALL body copy in ONE text box per new rule
  body(s,
    `OPENING (Sharon VO)\nAt Bank of America, we know that business owners are at the heart of communities all over the country. People who show up before anyone else and stay long after everyone leaves. Because at their core, entrepreneurs are visionaries. They know what's possible, and they need a partner who can help bring their dreams to life. That's the role Bank of America is honored to play. Because if you're building something that matters, we're in your corner. We have thirty-four hundred bankers who support more than four million businesses across the country. Each with their own story. Each with their own dream.\n\nPHILOSOPHY (Sharon ON CAMERA)\nThe philosophy at Bank of America is simple. People do business with people. When a business owner sits across from one of our bankers, our priority is to get to know you and your goals. We're your teammate.\n\nTHE PROOF (Sharon VO)\nWe have all the resources of a large bank along with all the local knowledge that comes from living in your community. Helping businesses grow is at the heart of what we do. We're proud to provide industry-leading advice, connections, and tools. In every situation, we're committed to growing responsibly and sustainably — ensuring everything we do aligns to our purpose of helping people live better financial lives.\n\nTHE COMMITMENT (Sharon ON CAMERA)\nWhen you need capital to take the next step — we're here. When it's time to expand your business to different markets — we're here. When the business you built becomes the legacy you leave — we're here. At Bank of America, we're on your corner, and we're in your corner. Every step of the way.`,
    0.5, 1.7, 7.4, 3.65, { fontSize: 8.5, lineSpacingMultiple: 1.1 }
  );

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SECTION DIVIDER — PRODUCTION
// ═══════════════════════════════════════════════════════════════════════════
{
  sectionDivB(pres, "P R O D U C T I O N");
  pg++;
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 19 — SHOOTING SCHEDULE
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "SHOOTING SCHEDULE  —  JUNE 25, 2026  (CHARLOTTE, NC)");
  hRule(s, 0.93);

  const blocks = [
    { time: "TBD – 9:30AM", head: "LOAD IN / SET UP", body: "Camera, lighting, sound. Full crew call at venue. DJI Transmission + Sony FX6 ×2 rigged. Cool high-key lighting tested and set for Sharon Miller's interview location before her call time." },
    { time: "9:30AM – 11:30AM", head: "EVENT COVERAGE — BREAKFAST & B-ROLL", body: "Multi-cam setup in place. Wide room energy + close intimate moments. Sharon Miller arrival shots. Nimble run-and-gun coverage of the networking and breakfast period." },
    { time: "11:30AM – 1:00PM", head: "SHARON MILLER INTERVIEW", body: "Boom + lav. Cool high-key setup (no shadows, bright, flattering — see lighting spec). BofA-pre-approved interview questions. Two camera angles. Portrait cutaway shots." },
    { time: "1:00PM – 3:00PM", head: "ROUNDTABLE COVERAGE + BUSINESS OWNER INTERVIEWS", body: "Lav mic 6–8 roundtable participants. Cover speakers and audience reactions. Composed portrait interviews with business owner subjects — DP-lit, intentional, not candid." },
    { time: "3:00PM – 5:00PM", head: "SHARON MILLER VO — BofA CORPORATE CENTER", body: "Move crew to BofA Corporate Center. Rebuild cool high-key setup. Record Sharon Miller VO with BofA-approved script. Corporate Center b-roll. Data offload. Wrap." },
  ];

  blocks.forEach((b, i) => {
    const y = 1.05 + i * 0.88;
    // Time column
    s.addText(b.time, {
      x: 0.5, y, w: 1.7, h: 0.3,
      fontSize: 9, bold: true, color: C.teal, fontFace: FONT, margin: 0
    });
    // Content
    s.addText(b.head, {
      x: 2.35, y, w: 5.5, h: 0.3,
      fontSize: 10.5, bold: true, color: C.titleGray, fontFace: FONT, margin: 0
    });
    s.addText(b.body, {
      x: 2.35, y: y + 0.3, w: 5.5, h: 0.5,
      fontSize: 9.5, color: C.bodyGray, fontFace: FONT, margin: 0, wrap: true
    });
    // Vertical time bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: 2.2, y, w: 0.04, h: 0.82,
      fill: { color: i % 2 === 0 ? C.teal : C.green },
      line: { color: i % 2 === 0 ? C.teal : C.green, width: 0 }
    });
    if (i < 4) hRule(s, y + 0.84);
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 20 — CAST / CHARACTERS
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CAST / CHARACTERS");
  hRule(s, 0.93);

  // Main subject
  s.addText("MAIN SUBJECT — BofA EXECUTIVE", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.24,
    fontSize: 9.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  s.addShape(pres.shapes.LINE, { x: 0.5, y: 1.35, w: 7.4, h: 0, line: { color: C.ruleGray, width: 0.5 } });

  // Sharon block
  photoBox(s, 0.5, 1.42, 1.5, 1.5, "[Sharon Miller\nPhoto]");
  s.addText("Sharon Miller", {
    x: 2.18, y: 1.42, w: 5.5, h: 0.42,
    fontSize: 22, bold: true, color: C.titleGray, fontFace: FONT2, margin: 0
  });
  s.addText("President of Business Banking  ·  Bank of America", {
    x: 2.18, y: 1.85, w: 5.5, h: 0.26,
    fontSize: 11, color: C.teal, fontFace: FONT, margin: 0
  });
  body(s, "One level from CEO. Sharon anchors the hero video with her executive VO and pull-aside interview at BofA Corporate Center Charlotte. The film's authority and heart. Camera setup is high priority — cool, bright, flattering.", 2.18, 2.15, 5.5, 0.7);

  hRule(s, 3.05);

  // Supporting — business owners
  s.addText("SUPPORTING — GROWTH TOUR PARTICIPANTS", {
    x: 0.5, y: 3.18, w: 7.4, h: 0.24,
    fontSize: 9.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.5, margin: 0
  });
  body(s, "Business owners participating in the Charlotte Growth Tour roundtable and breakfast. Names and titles to be confirmed via Run of Show from Tongal/BofA (June 15 kickoff). All talent releases required prior to shoot.", 0.5, 3.48, 7.4, 0.55);

  hRule(s, 4.1);
  s.addText("B-roll to include event attendees, volunteers, and staff in all their various activities and interactions.", {
    x: 0.5, y: 4.22, w: 7.4, h: 0.3,
    fontSize: 10, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 21 — LOCATION
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "LOCATION  —  JUNE 25, 2026");
  hRule(s, 0.93);

  const locs = [
    {
      head: "EVENT VENUE  —  CHARLOTTE, NC",
      sub: "Address TBD — confirmed via June 15 kickoff call with BofA",
      body: "The Business Banking Growth Tour breakfast and roundtable. Primary filming location. Two-camera setup for event coverage. Sharon Miller interview to take place here. Location release required from BofA/venue."
    },
    {
      head: "BofA CORPORATE CENTER  —  CHARLOTTE, NC",
      sub: "Bank of America Corporate Center, Charlotte, NC",
      body: "Sharon Miller pull-aside interviews and VO recording. Composed, formal setting — not the event. Cool high-key lighting setup rebuilt here for her final interview and voice-over. Location release provided by BofA."
    },
    {
      head: "CHARLOTTE CITY — EXTERIOR B-ROLL",
      sub: "Various city locations / morning",
      body: "Business district, local storefronts, Charlotte skyline. Opens the hero video. Conveys authentic local BofA presence. No location release needed for public exterior shots. Golden hour if schedule allows."
    },
  ];

  locs.forEach((loc, i) => {
    const y = 1.08 + i * 1.45;
    s.addText(loc.head, {
      x: 0.5, y, w: 7.4, h: 0.26,
      fontSize: 10.5, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.3, margin: 0
    });
    s.addText(loc.sub, {
      x: 0.5, y: y + 0.27, w: 7.4, h: 0.22,
      fontSize: 9.5, color: C.teal, fontFace: FONT, margin: 0
    });
    body(s, loc.body, 0.5, y + 0.52, 7.4, 0.78);
    if (i < 2) hRule(s, y + 1.38);
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 22 — CREW
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "CREW");
  hRule(s, 0.93);

  s.addText("KEY CREW", {
    x: 0.5, y: 1.08, w: 7.4, h: 0.26,
    fontSize: 9.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.5, margin: 0
  });

  const keyCrew = [
    { role: "DIRECTOR / EXECUTIVE PRODUCER", name: "Gerard Littlejohn", contact: "gerard@creators-collab.com" },
    { role: "DIRECTOR / PRODUCER", name: "Ernie Pierce", contact: "ernie@creators-collab.com" },
    { role: "DP / CINEMATOGRAPHER", name: "Kaya Comrie", contact: "kaya@creators-collab.com" },
    { role: "CINEMATOGRAPHER + EDITOR", name: "Terrence Wilson", contact: "terrence@creators-collab.com" },
  ];

  keyCrew.forEach((c, i) => {
    const x = i < 2 ? 0.5 : 4.0;
    const y = 1.42 + (i % 2) * 1.05;
    s.addText(c.role, {
      x, y, w: 3.3, h: 0.22,
      fontSize: 8, bold: true, color: C.lightGray, fontFace: FONT, charSpacing: 0.5, margin: 0
    });
    s.addText(c.name, {
      x, y: y + 0.22, w: 3.3, h: 0.35,
      fontSize: 16, bold: true, color: C.titleGray, fontFace: FONT2, margin: 0
    });
    s.addText(c.contact, {
      x, y: y + 0.58, w: 3.3, h: 0.22,
      fontSize: 9.5, color: C.tealDark, fontFace: FONT, margin: 0
    });
  });

  hRule(s, 3.62);

  s.addText("SUPPORT CREW", {
    x: 0.5, y: 3.72, w: 7.4, h: 0.26,
    fontSize: 9.5, bold: true, color: C.teal, fontFace: FONT, charSpacing: 0.5, margin: 0
  });

  const supportCrew = [
    ["AUDIO ENGINEER", "Alex Thompson"],
    ["TONGAL PRODUCER", "Catherine Chiocchi"],
    ["HAIR & MAKEUP", "TBD — Confirmed June 15"],
    ["PRODUCTION COORD.", "TBD"],
  ];

  const scCols = [0.5, 2.45, 4.4, 6.35];
  supportCrew.forEach((c, i) => {
    s.addText(c[0], {
      x: scCols[i], y: 4.05, w: 1.8, h: 0.22,
      fontSize: 8, bold: true, color: C.lightGray, fontFace: FONT, charSpacing: 0.3, margin: 0
    });
    s.addText(c[1], {
      x: scCols[i], y: 4.28, w: 1.8, h: 0.3,
      fontSize: 10.5, color: C.titleGray, fontFace: FONT, margin: 0
    });
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 23 — SHARON MILLER CAMERA & LIGHTING SPEC
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: C.white };
  rightPanel(s);
  slideTitle(s, "SHARON MILLER — CAMERA & LIGHTING APPROACH");
  s.addText("President of Business Banking, Bank of America  ·  One level from CEO  ·  Has specific on-camera preferences", {
    x: 0.5, y: 0.92, w: 7.4, h: 0.26,
    fontSize: 10, color: C.lightGray, fontFace: FONT, italic: true, margin: 0
  });
  hRule(s, 1.22);

  const specs = [
    { head: "OVERALL LOOK", body: "High-key, bright, editorial — NOT cinematic or dramatic. Think: national TV interview or corporate editorial, not film. Cool, clean, sophisticated. If it looks like a movie → wrong direction." },
    { head: "COLOR TEMPERATURE", body: "Cool undertones — 5600K to 6500K (daylight/cool daylight). Avoid warm/tungsten gels at all costs. Background and fill should read clean white or cool neutral." },
    { head: "KEY LIGHT", body: "Large, soft source — 4x4 Kino Flo or equivalent large softbox. Slightly elevated, camera-adjacent. Wrap the light — no hard edge falloff on face." },
    { head: "FILL & SHADOWS", body: "Heavy fill — near 1:1 ratio. Zero shadows on face. Use bounce card or secondary soft source on fill side. No Rembrandt. No side-lit drama. Flat and flattering." },
    { head: "BACKGROUND", body: "Light, clean, neutral — not dark or moody. Corporate Center environment: bright interior or curated backdrop. No busy or distracting elements behind her head." },
    { head: "COLOR GRADE / SATURATION", body: "Not super saturated — cool and restrained. Avoid warm LUTs, high-contrast grades. Target: clean broadcast-adjacent look, cool/neutral skin tones." },
  ];

  specs.forEach((sp, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = col === 0 ? 0.5 : 4.1;
    const y = 1.35 + row * 1.3;
    s.addText(sp.head, {
      x, y, w: 3.38, h: 0.26,
      fontSize: 9.5, bold: true, color: C.titleGray, fontFace: FONT, charSpacing: 0.3, margin: 0
    });
    s.addShape(pres.shapes.LINE, { x, y: y + 0.28, w: 3.38, h: 0, line: { color: C.teal, width: 0.5 } });
    body(s, sp.body, x, y + 0.38, 3.38, 0.82);
  });

  // Footer note
  s.addText("KAYA COMRIE  ·  DP / Lighting Lead  ·  Owns this setup. Arrive with time to test before Sharon is on set.", {
    x: 0.5, y: 5.3, w: 7.4, h: 0.22,
    fontSize: 9, color: C.teal, bold: true, fontFace: FONT, italic: true, align: "center", margin: 0
  });

  pageNum(s, pg++);
}

// ═══════════════════════════════════════════════════════════════════════════
// SLIDE 24 — THANK YOU (full bleed style)
// ═══════════════════════════════════════════════════════════════════════════
{
  let s = pres.addSlide();
  s.background = { color: "1A2A35" };
  photoBox(s, 0, 0, PG_W, PG_H, "[FULL-BLEED CLOSING PHOTO\nCharlotte skyline or event hero shot]");

  s.addText("THANK YOU!", {
    x: 0.5, y: 4.5, w: 5, h: 0.65,
    fontSize: 32, bold: true, color: C.white, fontFace: FONT2, margin: 0
  });

  s.addText([
    { text: "GERARD LITTLEJOHN  |  EXECUTIVE PRODUCER\n", options: { bold: true, breakLine: true } },
    { text: "gerard@creators-collab.com\n", options: { breakLine: true } },
    { text: "www.creators-collab.com", options: {} },
  ], {
    x: 6.2, y: 4.38, w: 3.6, h: 0.9,
    fontSize: 9.5, color: C.white, fontFace: FONT, align: "right", margin: 0
  });
}

// ─────────────────────────────────────────────────────────────────────────────
pres.writeFile({ fileName: "/sessions/confident-gallant-feynman/mnt/outputs/CC_BofA_ProductionBook_v2.pptx" })
  .then(() => console.log("Bible v2 done."))
  .catch(e => { console.error(e); process.exit(1); });
