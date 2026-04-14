// build-pptx.js — Generuje prezentacja.pptx z treścią slajdów
// Uruchom: node build-pptx.js

const pptxgen = require("pptxgenjs");
const path    = require("path");

// ─── PATHS ────────────────────────────────────────────────────────────────────
const ASSETS = path.join(__dirname, "assets");
const OUTPUT = path.join(__dirname, "prezentacja.pptx");

// ─── DESIGN TOKENS ────────────────────────────────────────────────────────────
const BG       = "141313";
const WHITE    = "FAFBFD";
const GRAY     = "DDDDDD";
const DIM      = "777777";
const GREEN    = "3DFFD0";
const RED      = "FF6B6B";
const LIGHT_BG = "C8D4D9";   // left panel on title/closing slide
const FONT     = "Calibri";

// ─── LAYOUT ───────────────────────────────────────────────────────────────────
const W        = 13.3;       // slide width  (LAYOUT_WIDE)
const H        = 7.5;        // slide height
const M        = 0.6;        // horizontal margin
const HDR_H    = 0.68;       // header height
const CONTENT_Y= HDR_H + 0.1;
const CONTENT_H= H - CONTENT_Y - 0.1;

// ─── PRESENTATION ─────────────────────────────────────────────────────────────
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.author = "Jakub Bednarz";
pres.title  = "Jak stracić przyjaciół i zaoszczędzić 35 000 PLN";

// ─── HELPERS ──────────────────────────────────────────────────────────────────

const SUBTITLE = "Jak stracić przyjaciół i zaoszczędzić 35 000 PLN";

function addHeader(slide) {
  // Background bar
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: W, h: HDR_H,
    fill: { color: BG }, line: { color: BG, width: 0 }
  });
  // Separator
  slide.addShape(pres.shapes.LINE, {
    x: 0, y: HDR_H, w: W, h: 0,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // BRAVE badge — two adjacent rectangles sharing a border
  const bx = M;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: bx, y: 0.17, w: 0.6, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("BRAVE", {
    x: bx, y: 0.17, w: 0.6, h: 0.34,
    fontSize: 8.5, fontFace: FONT, bold: true, color: WHITE,
    align: "center", valign: "middle", margin: 0
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: bx + 0.6, y: 0.17, w: 0.95, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("AI COMMUNITY", {
    x: bx + 0.6, y: 0.17, w: 0.95, h: 0.34,
    fontSize: 6.5, fontFace: FONT, color: WHITE, charSpacing: 1.5,
    align: "center", valign: "middle", margin: 0
  });

  // Subtitle
  slide.addText(SUBTITLE, {
    x: bx + 1.75, y: 0.17, w: 8.0, h: 0.34,
    fontSize: 11, fontFace: FONT, color: GRAY,
    valign: "middle", margin: 0
  });

  // AIPH logo (right)
  slide.addText([
    { text: "AI_Product", options: { breakLine: true } },
    { text: "Heroes" }
  ], {
    x: W - M - 1.3, y: 0.1, w: 1.3, h: 0.5,
    fontSize: 11, fontFace: FONT, bold: true, color: WHITE,
    align: "right", valign: "middle", margin: 0
  });
}

function addLabel(slide, text, x, y, green = false) {
  const tw = Math.max(1.4, text.length * 0.088 + 0.4);
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: tw, h: 0.25,
    fill: { color: BG },
    line: { color: green ? GREEN : "555555", width: 1 }
  });
  slide.addText(text.toUpperCase(), {
    x, y, w: tw, h: 0.25,
    fontSize: 7.5, fontFace: FONT, charSpacing: 2.5,
    color: green ? GREEN : GRAY,
    align: "center", valign: "middle", margin: 0
  });
  return tw;
}

function img(name) {
  return path.join(ASSETS, name);
}

// Slide background — all slides dark
function darkSlide() {
  const slide = pres.addSlide();
  slide.background = { color: BG };
  return slide;
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 1 — TYTUŁ
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  const splitX = 5.3; // left photo panel width

  // Left: photo panel
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: splitX, h: H,
    fill: { color: LIGHT_BG }, line: { color: LIGHT_BG, width: 0 }
  });
  slide.addImage({
    path: img("jakub-photo.png"),
    x: 0, y: 0, w: splitX, h: H,
    sizing: { type: "cover", w: splitX, h: H }
  });

  // Right: dark content
  // Event badge top right
  slide.addText("#2 MEETUP in Poznań", {
    x: splitX + 0.5, y: 0.3, w: W - splitX - 0.7, h: 0.3,
    fontSize: 11, fontFace: FONT, color: GRAY, align: "right", margin: 0
  });
  slide.addText([
    { text: "AI_Product", options: { breakLine: true } },
    { text: "Heroes" }
  ], {
    x: splitX + 0.5, y: 0.65, w: W - splitX - 0.7, h: 0.55,
    fontSize: 13, fontFace: FONT, bold: true, color: WHITE, align: "right", margin: 0
  });

  // Main title
  slide.addText([
    { text: "Jak stracić przyjaciół", options: { breakLine: true } },
    { text: "i zaoszczędzić ", options: { color: WHITE } },
    { text: "35 000 PLN", options: { color: GREEN, breakLine: true } },
    { text: "budując aplikacje", options: { breakLine: true } },
    { text: "z Claude i Lovable" }
  ], {
    x: splitX + 0.5, y: 1.4, w: W - splitX - 0.8, h: 3.5,
    fontSize: 36, fontFace: FONT, color: WHITE,
    lineSpacingMultiple: 1.1, margin: 0
  });

  // Name + role
  slide.addText("Jakub Bednarz", {
    x: splitX + 0.5, y: 5.1, w: W - splitX - 0.8, h: 0.55,
    fontSize: 26, fontFace: FONT, bold: true, color: WHITE, margin: 0
  });
  slide.addText([
    { text: "Co-Founder @ MMLC.pl & Vytal Poland", options: { breakLine: true } },
    { text: "Business & PM Consultant" }
  ], {
    x: splitX + 0.5, y: 5.72, w: W - splitX - 0.8, h: 0.7,
    fontSize: 14, fontFace: FONT, color: GRAY, margin: 0
  });

  // BRAVE badge bottom left of right panel
  slide.addShape(pres.shapes.RECTANGLE, {
    x: splitX + 0.5, y: H - 0.65, w: 0.6, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("BRAVE", {
    x: splitX + 0.5, y: H - 0.65, w: 0.6, h: 0.34,
    fontSize: 8.5, fontFace: FONT, bold: true, color: WHITE,
    align: "center", valign: "middle", margin: 0
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: splitX + 1.1, y: H - 0.65, w: 0.95, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("AI COMMUNITY", {
    x: splitX + 1.1, y: H - 0.65, w: 0.95, h: 0.34,
    fontSize: 6.5, fontFace: FONT, color: WHITE, charSpacing: 1.5,
    align: "center", valign: "middle", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 2 — HISTORIA 35 000 PLN
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.3;

  // Left: big number
  addLabel(slide, "3 lata temu · MMLC", M, cy);
  slide.addText("35k", {
    x: M, y: cy + 0.35, w: 3.8, h: 2.8,
    fontSize: 130, fontFace: FONT, bold: true, color: WHITE,
    valign: "top", margin: 0
  });
  slide.addText("PLN", {
    x: M, y: cy + 3.1, w: 3.8, h: 0.6,
    fontSize: 32, fontFace: FONT, color: GRAY, margin: 0
  });
  slide.addText("+ tygodnie z bramką płatności", {
    x: M, y: cy + 3.75, w: 3.8, h: 0.35,
    fontSize: 14, fontFace: FONT, color: DIM, margin: 0
  });

  // Divider
  slide.addShape(pres.shapes.LINE, {
    x: 4.9, y: CONTENT_Y + 0.2, w: 0, h: H - CONTENT_Y - 0.3,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // Right: story steps
  slide.addText("Jak do tego doszło?", {
    x: 5.3, y: cy, w: W - 5.3 - M, h: 0.45,
    fontSize: 22, fontFace: FONT, bold: true, color: WHITE, margin: 0
  });

  const steps = [
    { icon: "🗣️", text: 'Zapytaliśmy klientów: "Czy skorzystalibyście?"', sub: "→ Wszyscy mówili: TAK.", subColor: GREEN },
    { icon: "💸", text: "Zainwestowaliśmy 35k PLN + tygodnie z bramką płatności" },
    { icon: "☎️", text: "Klienci... woleli zadzwonić do opiekuna.", sub: '"Bo chcę się upewnić czy to wpisywać..."', subColor: DIM, bad: true },
    { icon: "❌", text: "Klasyczny say/do gap — kosztował nas fortunę", bad: true },
  ];

  steps.forEach((s, i) => {
    const sy = cy + 0.6 + i * 1.3;
    slide.addText(s.icon, {
      x: 5.3, y: sy, w: 0.55, h: 0.45,
      fontSize: 20, fontFace: FONT, margin: 0
    });
    slide.addText(s.text, {
      x: 5.95, y: sy, w: W - 6.0 - M, h: 0.45,
      fontSize: 17, fontFace: FONT, color: s.bad ? RED : WHITE,
      bold: s.bad, margin: 0
    });
    if (s.sub) {
      slide.addText(s.sub, {
        x: 5.95, y: sy + 0.48, w: W - 6.0 - M, h: 0.3,
        fontSize: 13, fontFace: FONT, color: s.subColor || GRAY, margin: 0
      });
    }
    if (i < steps.length - 1) {
      slide.addShape(pres.shapes.LINE, {
        x: 5.3, y: sy + (s.sub ? 0.88 : 0.55), w: W - 5.3 - M, h: 0,
        line: { color: "2A2A2A", width: 0.5 }
      });
    }
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 3 — WTEDY vs DZIŚ
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const mid   = W / 2;
  const cy    = CONTENT_Y + 0.25;
  const colW  = mid - M - 0.2;

  // Left column: Wtedy
  addLabel(slide, "Wtedy (2022)", M, cy);

  const wtedy = [
    { num: "1.", txt: "Zapytaliśmy klientów", hi: 'Wszyscy mówili: "TAK!"', hiColor: GREEN },
    { num: "2.", txt: "Brief → wycena → sprint → QA → odbiór" },
    { num: "3.", txt: "Negocjacje z bramką płatności (tygodnie)" },
    { num: "4.", txt: "Klienci woleli zadzwonić do opiekuna", bad: true },
  ];
  wtedy.forEach((s, i) => {
    const sy = cy + 0.4 + i * 0.62;
    slide.addText(s.num, {
      x: M, y: sy, w: 0.35, h: 0.35,
      fontSize: 13, fontFace: FONT, color: DIM, margin: 0
    });
    slide.addText([
      { text: s.txt, options: { color: s.bad ? RED : GRAY } },
      ...(s.hi ? [{ text: "  " + s.hi, options: { color: s.hiColor, bold: true } }] : [])
    ], {
      x: M + 0.4, y: sy, w: colW - 0.4, h: 0.35,
      fontSize: 13, fontFace: FONT, valign: "middle", margin: 0
    });
  });

  slide.addText("35 000 PLN", {
    x: M, y: cy + 0.4 + 4 * 0.62, w: colW, h: 0.55,
    fontSize: 28, fontFace: FONT, bold: true, color: WHITE, margin: 0
  });
  slide.addText("+ kilka miesięcy + bramka płatności", {
    x: M, y: cy + 0.4 + 4 * 0.62 + 0.57, w: colW, h: 0.3,
    fontSize: 13, fontFace: FONT, color: GRAY, margin: 0
  });

  // BDO screenshot
  const imgY = cy + 0.4 + 4 * 0.62 + 0.95;
  const imgH = H - imgY - 0.3;
  slide.addImage({
    path: img("formularz-bdo.png"),
    x: M, y: imgY, w: colW, h: imgH,
    sizing: { type: "cover", w: colW, h: imgH }
  });

  // Divider
  slide.addShape(pres.shapes.LINE, {
    x: mid, y: CONTENT_Y + 0.1, w: 0, h: H - CONTENT_Y - 0.2,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // Right column: Dziś
  const rx = mid + 0.3;
  addLabel(slide, "Dziś (2025)", rx, cy, true);

  const dzis = [
    { num: "1.", txt: "W weekend budujesz prototyp" },
    { num: "2.", txt: "Dajesz klientom do klikania" },
    { num: "3.", txt: "Widzisz czy faktycznie korzystają", good: true },
    { num: "4.", txt: "Decydujesz czy inwestować dalej", good: true },
  ];
  dzis.forEach((s, i) => {
    const sy = cy + 0.4 + i * 0.62;
    slide.addText(s.num, {
      x: rx, y: sy, w: 0.35, h: 0.35,
      fontSize: 13, fontFace: FONT, color: DIM, margin: 0
    });
    slide.addText(s.txt, {
      x: rx + 0.4, y: sy, w: colW - 0.4, h: 0.35,
      fontSize: 13, fontFace: FONT, color: s.good ? GREEN : GRAY,
      bold: s.good, margin: 0, valign: "middle"
    });
  });

  slide.addText("~0 PLN*", {
    x: rx, y: cy + 0.4 + 4 * 0.62, w: colW, h: 0.55,
    fontSize: 28, fontFace: FONT, bold: true, color: GREEN, margin: 0
  });
  slide.addText([
    { text: "+ weekend  ", options: { color: GRAY } },
    { text: " *koszt subskrypcji", options: { color: DIM, fontSize: 11 } }
  ], {
    x: rx, y: cy + 0.4 + 4 * 0.62 + 0.57, w: colW, h: 0.3,
    fontSize: 13, fontFace: FONT, margin: 0
  });

  // Insight box
  const ibY = cy + 0.4 + 4 * 0.62 + 0.98;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: colW, h: 0.8,
    fill: { color: "0D2420" }, line: { color: GREEN, width: 2 }
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: 0.05, h: 0.8,
    fill: { color: GREEN }, line: { color: GREEN, width: 0 }
  });
  slide.addText("Walidacja założenia zanim zaczniesz\nrozmawiać z jakimkolwiek dostawcą.", {
    x: rx + 0.15, y: ibY, w: colW - 0.2, h: 0.8,
    fontSize: 13, fontFace: FONT, color: WHITE,
    valign: "middle", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 4 — STACK WEEKENDOWY
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;

  slide.addText("Waliduj pomysł w weekend.", {
    x: M, y: cy, w: W - 2 * M, h: 0.75,
    fontSize: 40, fontFace: FONT, color: WHITE, margin: 0
  });
  slide.addText("Mój stack — od idei do działającego prototypu", {
    x: M, y: cy + 0.8, w: W - 2 * M, h: 0.35,
    fontSize: 16, fontFace: FONT, color: GRAY, margin: 0
  });

  const cards = [
    { emoji: "🧠", title: "Claude",   desc: "Logika, prompty,\nedge cases, review kodu",   highlight: false },
    { emoji: "🎨", title: "Lovable",  desc: "Frontend, pełny stack,\nUI w minuty",           highlight: true  },
    { emoji: "🗄️", title: "Supabase", desc: "Baza danych,\nauth, storage",                  highlight: false },
  ];

  const cardW = 2.8;
  const cardH = H - (cy + 1.3) - 0.2;
  const cardY = cy + 1.3;

  cards.forEach((c, i) => {
    const cx = M + i * (cardW + 0.25);
    const fillColor = c.highlight ? "1A4A3C" : "1C1C1C";
    const borderColor = c.highlight ? GREEN : GRAY;

    slide.addShape(pres.shapes.RECTANGLE, {
      x: cx, y: cardY, w: cardW, h: cardH,
      fill: { color: fillColor },
      line: { color: borderColor, width: c.highlight ? 1.5 : 0.75 }
    });
    slide.addText(c.emoji, {
      x: cx + 0.25, y: cardY + 0.3, w: cardW - 0.5, h: 0.7,
      fontSize: 36, fontFace: FONT, margin: 0
    });
    slide.addText(c.title, {
      x: cx + 0.25, y: cardY + cardH - 1.3, w: cardW - 0.5, h: 0.55,
      fontSize: 28, fontFace: FONT, bold: true,
      color: c.highlight ? GREEN : WHITE, margin: 0
    });
    slide.addText(c.desc, {
      x: cx + 0.25, y: cardY + cardH - 0.75, w: cardW - 0.5, h: 0.65,
      fontSize: 13, fontFace: FONT,
      color: c.highlight ? "9EEEDD" : GRAY, margin: 0
    });
  });

  // Right: punchline
  const pX = M + 3 * (cardW + 0.25) + 0.1;
  const pW = W - pX - M;
  slide.addText("Koszt startu:", {
    x: pX, y: cardY + 0.6, w: pW, h: 0.4,
    fontSize: 22, fontFace: FONT, color: WHITE, margin: 0
  });
  slide.addText("~50 PLN", {
    x: pX, y: cardY + 1.1, w: pW, h: 0.9,
    fontSize: 52, fontFace: FONT, bold: true, color: GREEN, margin: 0
  });
  slide.addText("miesięcznie", {
    x: pX, y: cardY + 2.05, w: pW, h: 0.35,
    fontSize: 18, fontFace: FONT, color: GRAY, margin: 0
  });
  slide.addText("Ale jest pewien haczyk...", {
    x: pX, y: cardY + 2.6, w: pW, h: 0.35,
    fontSize: 15, fontFace: FONT, color: DIM, margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 5 — 12 LAT CZATU
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;

  // Big number
  slide.addText("12", {
    x: M, y: cy, w: 4.0, h: H - cy - 0.3,
    fontSize: 200, fontFace: FONT, bold: true, color: WHITE,
    valign: "top", margin: 0
  });
  slide.addText("lat", {
    x: M, y: cy + 3.8, w: 4.0, h: 0.7,
    fontSize: 36, fontFace: FONT, color: GRAY, margin: 0
  });

  // Divider
  slide.addShape(pres.shapes.LINE, {
    x: 4.8, y: CONTENT_Y + 0.2, w: 0, h: H - CONTENT_Y - 0.4,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // Right: description
  const rx = 5.2;
  const rw = W - rx - M;

  slide.addText("1 czat polityczny.\nDoroczne wybory na admina.", {
    x: rx, y: cy, w: rw, h: 1.2,
    fontSize: 28, fontFace: FONT, color: WHITE, margin: 0
  });

  const items = [
    { icon: "✓", text: "Zamachy stanu",   good: true },
    { icon: "✓", text: "Koalicje",        good: true },
    { icon: "✓", text: "Zdrady",          good: true },
    { icon: "✗", text: "Porządne narzędzie do głosowania", dim: true },
  ];

  items.forEach((it, i) => {
    const iy = cy + 1.4 + i * 0.72;
    slide.addShape(pres.shapes.LINE, {
      x: rx, y: iy + 0.68, w: rw, h: 0,
      line: { color: "252525", width: 0.5 }
    });
    slide.addText(it.icon, {
      x: rx, y: iy, w: 0.4, h: 0.55,
      fontSize: 18, fontFace: FONT,
      color: it.good ? GREEN : it.dim ? "444444" : RED,
      margin: 0
    });
    slide.addText(it.text, {
      x: rx + 0.45, y: iy, w: rw - 0.5, h: 0.55,
      fontSize: 18, fontFace: FONT,
      color: it.dim ? "555555" : GRAY,
      valign: "middle", margin: 0
    });
  });

  // Insight
  const ibY = cy + 1.4 + 4 * 0.72 + 0.2;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: rw, h: 0.8,
    fill: { color: "1C1C1C" }, line: { color: "333333", width: 1 }
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: 0.05, h: 0.8,
    fill: { color: "444444" }, line: { color: "444444", width: 0 }
  });
  slide.addText('Powiedziałem: "Zrobię to sam."', {
    x: rx + 0.2, y: ibY, w: rw - 0.25, h: 0.8,
    fontSize: 16, fontFace: FONT, bold: true, color: WHITE,
    valign: "middle", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 6 — APLIKACJA DO GŁOSOWANIA
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;
  const textW = 4.2;

  addLabel(slide, "Lovable · 2 godziny", M, cy, true);

  slide.addText("Zbudowałem\nto sam.", {
    x: M, y: cy + 0.38, w: textW, h: 1.8,
    fontSize: 42, fontFace: FONT, color: WHITE, margin: 0
  });

  const bullets = [
    "Weryfikacja emailem.",
    "Rundy eliminacyjne.",
    "Głosowanie na admina."
  ];
  bullets.forEach((b, i) => {
    slide.addText("— " + b, {
      x: M, y: cy + 2.3 + i * 0.45, w: textW, h: 0.4,
      fontSize: 16, fontFace: FONT, color: GRAY, margin: 0
    });
  });

  slide.addText("Byłem z siebie dumny.", {
    x: M, y: cy + 4.0, w: textW, h: 0.35,
    fontSize: 14, fontFace: FONT, color: DIM, italic: true, margin: 0
  });

  // Screenshots
  const imgX  = M + textW + 0.4;
  const imgW  = (W - imgX - M - 0.2) / 2;
  const imgH  = H - CONTENT_Y - 0.4;

  slide.addImage({
    path: img("voting-main.png"),
    x: imgX, y: CONTENT_Y + 0.2, w: imgW, h: imgH,
    sizing: { type: "contain", w: imgW, h: imgH }
  });
  slide.addImage({
    path: img("voting-results.png"),
    x: imgX + imgW + 0.2, y: CONTENT_Y + 0.2, w: imgW, h: imgH,
    sizing: { type: "contain", w: imgW, h: imgH }
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 7 — REAKCJE Z CZATU (3 panele)
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;

  slide.addText("Odpaliłem. Chłopaki zagłosowali.", {
    x: M, y: cy, w: W - 2 * M, h: 0.55,
    fontSize: 34, fontFace: FONT, color: WHITE, margin: 0
  });
  slide.addText("I zaraz zaczęły spływać wiadomości...", {
    x: M, y: cy + 0.6, w: W - 2 * M, h: 0.3,
    fontSize: 16, fontFace: FONT, color: GRAY, margin: 0
  });

  const panels = [
    { label: "💬 Reakcja #1", file: "chat-01.png", border: "2A2A2A", labelColor: GRAY },
    { label: "⚠️ Reakcja #2",  file: "chat-02.png", border: "5A4A00", labelColor: "FFD700" },
    { label: "💀 Reakcja #3",  file: "chat-03.png", border: "4A1A1A", labelColor: RED },
  ];

  const panelW = (W - 2 * M - 0.4) / 3;
  const panelY = cy + 1.05;
  const panelH = H - panelY - 0.55;
  const labelH = 0.35;
  const chatH  = panelH - labelH;

  panels.forEach((p, i) => {
    const px = M + i * (panelW + 0.2);

    slide.addShape(pres.shapes.RECTANGLE, {
      x: px, y: panelY, w: panelW, h: panelH,
      fill: { color: "161616" }, line: { color: p.border, width: 1 }
    });
    slide.addText(p.label, {
      x: px + 0.15, y: panelY + 0.05, w: panelW - 0.3, h: labelH - 0.1,
      fontSize: 12, fontFace: FONT, color: p.labelColor,
      valign: "middle", margin: 0
    });
    slide.addShape(pres.shapes.LINE, {
      x: px, y: panelY + labelH, w: panelW, h: 0,
      line: { color: p.border, width: 0.75 }
    });

    const chatFile = path.join(ASSETS, p.file);
    const fs = require("fs");
    if (fs.existsSync(chatFile)) {
      slide.addImage({
        path: chatFile,
        x: px + 0.1, y: panelY + labelH + 0.1, w: panelW - 0.2, h: chatH - 0.2,
        sizing: { type: "contain", w: panelW - 0.2, h: chatH - 0.2 }
      });
    } else {
      slide.addText("[Wstaw: " + p.file + "]", {
        x: px + 0.1, y: panelY + labelH + 0.1, w: panelW - 0.2, h: chatH - 0.2,
        fontSize: 13, fontFace: FONT, color: "444444",
        align: "center", valign: "middle", margin: 0
      });
    }
  });

  // Punchline
  slide.addShape(pres.shapes.RECTANGLE, {
    x: M, y: H - 0.48, w: W - 2 * M, h: 0.38,
    fill: { color: "0D2420" }, line: { color: GREEN, width: 1 }
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: M, y: H - 0.48, w: 0.05, h: 0.38,
    fill: { color: GREEN }, line: { color: GREEN, width: 0 }
  });
  slide.addText('"To był mój najgorszy code review w życiu. Od ludzi, którzy nie wiedzą czym jest code review."', {
    x: M + 0.2, y: H - 0.48, w: W - 2 * M - 0.25, h: 0.38,
    fontSize: 13, fontFace: FONT, italic: true, color: WHITE,
    valign: "middle", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 8 — MECHANIKA > FRONTEND
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;
  addLabel(slide, "Lekcja #1", M, cy);

  // Left: big statement
  const lw = 4.5;
  slide.addText("Frontend", {
    x: M, y: cy + 0.4, w: lw, h: 1.1,
    fontSize: 70, fontFace: FONT, bold: true, color: WHITE, margin: 0
  });
  slide.addText("≠", {
    x: M, y: cy + 1.55, w: lw, h: 0.85,
    fontSize: 70, fontFace: FONT, bold: true, color: "2A2A2A", margin: 0
  });
  slide.addText("Produkt", {
    x: M, y: cy + 2.45, w: lw, h: 1.1,
    fontSize: 70, fontFace: FONT, bold: true, color: GREEN, margin: 0
  });

  // Divider
  slide.addShape(pres.shapes.LINE, {
    x: lw + M + 0.4, y: CONTENT_Y + 0.2, w: 0, h: H - CONTENT_Y - 0.4,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // Right: issues
  const rx = lw + M + 0.7;
  const rw = W - rx - M;

  slide.addText("Co pominąłem:", {
    x: rx, y: cy, w: rw, h: 0.4,
    fontSize: 18, fontFace: FONT, color: GRAY, margin: 0
  });

  const issues = [
    "Walidacja = tylko mail, zero hasła",
    "Poprawki resetowały się po każdej rundzie",
    "Nieparzysta liczba głosów → crash",
    "Zero testów end-to-end",
  ];
  issues.forEach((txt, i) => {
    const iy = cy + 0.55 + i * 0.78;
    slide.addShape(pres.shapes.LINE, {
      x: rx, y: iy + 0.72, w: rw, h: 0,
      line: { color: "252525", width: 0.5 }
    });
    slide.addText("⚠", {
      x: rx, y: iy + 0.1, w: 0.45, h: 0.45,
      fontSize: 18, fontFace: FONT, color: RED, margin: 0
    });
    slide.addText(txt, {
      x: rx + 0.5, y: iy + 0.1, w: rw - 0.55, h: 0.45,
      fontSize: 17, fontFace: FONT, color: GRAY, valign: "middle", margin: 0
    });
  });

  // Insight
  const ibY = cy + 0.55 + 4 * 0.78 + 0.2;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: rw, h: 0.85,
    fill: { color: "0D2420" }, line: { color: GREEN, width: 1.5 }
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: rx, y: ibY, w: 0.06, h: 0.85,
    fill: { color: GREEN }, line: { color: GREEN, width: 0 }
  });
  slide.addText("Zanim zaczniesz promptować UI —\nnapisz zasady działania jak do gry planszowej.", {
    x: rx + 0.2, y: ibY, w: rw - 0.25, h: 0.85,
    fontSize: 14, fontFace: FONT, bold: true, color: WHITE,
    valign: "middle", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 9 — AI SLOP
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;
  addLabel(slide, "Lekcja #2", M, cy);

  slide.addText([
    { text: "Każdy chce żeby wyglądało jak produkt, nie jak " },
    { text: "AI slop", options: { color: DIM } },
    { text: "." }
  ], {
    x: M, y: cy + 0.38, w: W - 2 * M, h: 0.7,
    fontSize: 30, fontFace: FONT, color: WHITE, margin: 0
  });

  const panelW = (W - 2 * M - 0.35) / 2;
  const panelY = cy + 1.25;
  const panelH = H - panelY - 0.3;

  // Before panel
  slide.addShape(pres.shapes.RECTANGLE, {
    x: M, y: panelY, w: panelW, h: panelH,
    fill: { color: "180A0A" }, line: { color: "3A1A1A", width: 1 }
  });
  slide.addText("✗  Default AI output", {
    x: M + 0.2, y: panelY + 0.12, w: panelW - 0.4, h: 0.35,
    fontSize: 12, fontFace: FONT, charSpacing: 1.5, color: RED,
    margin: 0
  });
  slide.addShape(pres.shapes.LINE, {
    x: M, y: panelY + 0.5, w: panelW, h: 0,
    line: { color: "3A1A1A", width: 0.75 }
  });
  slide.addText("🤢", {
    x: M, y: panelY + 0.9, w: panelW, h: 0.8,
    fontSize: 48, fontFace: FONT, align: "center", margin: 0
  });
  slide.addText('"Make it look good"', {
    x: M + 0.3, y: panelY + 1.85, w: panelW - 0.6, h: 0.4,
    fontSize: 16, fontFace: FONT, color: GRAY, align: "center", margin: 0
  });
  slide.addText("Bootstrap + niebieski przycisk + Arial", {
    x: M + 0.3, y: panelY + 2.35, w: panelW - 0.6, h: 0.35,
    fontSize: 13, fontFace: FONT, color: DIM, align: "center", margin: 0
  });

  // After panel
  const ap = M + panelW + 0.35;
  slide.addShape(pres.shapes.RECTANGLE, {
    x: ap, y: panelY, w: panelW, h: panelH,
    fill: { color: "0A180F" }, line: { color: "1A4A2A", width: 1.5 }
  });
  slide.addText("✓  Po dobrym prompcie", {
    x: ap + 0.2, y: panelY + 0.12, w: panelW - 0.4, h: 0.35,
    fontSize: 12, fontFace: FONT, charSpacing: 1.5, color: GREEN,
    margin: 0
  });
  slide.addShape(pres.shapes.LINE, {
    x: ap, y: panelY + 0.5, w: panelW, h: 0,
    line: { color: "1A4A2A", width: 0.75 }
  });
  slide.addText("✨", {
    x: ap, y: panelY + 0.9, w: panelW, h: 0.8,
    fontSize: 48, fontFace: FONT, align: "center", margin: 0
  });
  slide.addText('"Ref: Linear.app, dark mode,\nDM Sans, #141313, zielony akcent"', {
    x: ap + 0.3, y: panelY + 1.85, w: panelW - 0.6, h: 0.7,
    fontSize: 15, fontFace: FONT, color: WHITE, align: "center", margin: 0
  });
  slide.addText("Pokaż AI screenshoty — nie opisuj słowami", {
    x: ap + 0.3, y: panelY + 2.7, w: panelW - 0.6, h: 0.35,
    fontSize: 13, fontFace: FONT, color: GREEN, align: "center", margin: 0
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 10 — TOP 5 ZASOBÓW
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  addHeader(slide);

  const cy = CONTENT_Y + 0.2;
  const lw = 3.5;

  // Left title
  slide.addText("5 zasobów które\nzmieniły mój workflow", {
    x: M, y: cy, w: lw, h: 1.5,
    fontSize: 28, fontFace: FONT, color: WHITE, margin: 0
  });
  slide.addText("Dla osób bez technicznego\nbackgroundu", {
    x: M, y: cy + 1.6, w: lw, h: 0.65,
    fontSize: 14, fontFace: FONT, color: GRAY, margin: 0
  });

  // Divider
  slide.addShape(pres.shapes.LINE, {
    x: lw + M + 0.3, y: CONTENT_Y + 0.2, w: 0, h: H - CONTENT_Y - 0.4,
    line: { color: "2A2A2A", width: 0.75 }
  });

  // Right: resources
  const rx = lw + M + 0.55;
  const rw = W - rx - M;

  const resources = [
    { icon: "🎨", name: "tasteskill.dev", desc: "Znacząco poprawia wyjściowy projekt — nawet bez pomysłu wychodzi przyzwoity design" },
    { icon: "🔒", name: "VibeSec Skill", url: "github.com/BehiSecc/VibeSec-Skill", desc: "Analiza vibe-coded projektu pod kątem dziur w zabezpieczeniach" },
    { icon: "💡", name: "netfolio.io / Mobbin", desc: "Inspiracje UX — pokazuj AI screenshoty, nie opisuj słowami" },
    { icon: "🏗️", name: "Lovable / Replit / Base44", desc: "Logowanie, płatności, baza danych → używaj platform z tym wbudowanym bezpiecznie" },
    { icon: "🐙", name: "GitHub / Twitter / Reddit", desc: "Cała aktualna wiedza jest tam za darmo — obserwuj, szukaj, steal like an artist" },
  ];

  const rowH = (H - cy - 0.35) / resources.length;

  resources.forEach((r, i) => {
    const ry = cy + i * rowH;
    if (i > 0) {
      slide.addShape(pres.shapes.LINE, {
        x: rx, y: ry, w: rw, h: 0,
        line: { color: "252525", width: 0.5 }
      });
    }
    slide.addText(r.icon, {
      x: rx, y: ry + 0.12, w: 0.5, h: 0.5,
      fontSize: 22, fontFace: FONT, margin: 0
    });
    slide.addText([
      { text: r.name, options: { bold: true, color: WHITE } },
      ...(r.url ? [{ text: "  " + r.url, options: { color: GREEN, fontSize: 11 } }] : [])
    ], {
      x: rx + 0.55, y: ry + 0.1, w: rw - 0.6, h: 0.38,
      fontSize: 16, fontFace: FONT, color: WHITE, margin: 0
    });
    slide.addText(r.desc, {
      x: rx + 0.55, y: ry + 0.5, w: rw - 0.6, h: rowH - 0.58,
      fontSize: 13, fontFace: FONT, color: GRAY, margin: 0
    });
  });
}

// ══════════════════════════════════════════════════════════════════════════════
// SLIDE 11 — ZAMKNIĘCIE
// ══════════════════════════════════════════════════════════════════════════════
{
  const slide = darkSlide();
  const splitX = 5.3;

  // Left: photo
  slide.addShape(pres.shapes.RECTANGLE, {
    x: 0, y: 0, w: splitX, h: H,
    fill: { color: "1A2630" }, line: { color: "1A2630", width: 0 }
  });
  slide.addImage({
    path: img("jakub-photo.png"),
    x: 0, y: 0, w: splitX, h: H,
    sizing: { type: "cover", w: splitX, h: H },
    transparency: 35
  });

  // Right: content
  slide.addText([
    { text: "AI_Product", options: { breakLine: true } },
    { text: "Heroes" }
  ], {
    x: splitX + 0.5, y: 0.25, w: W - splitX - 0.7, h: 0.55,
    fontSize: 13, fontFace: FONT, bold: true, color: WHITE, align: "right", margin: 0
  });

  slide.addText("WNIOSEK", {
    x: splitX + 0.5, y: 1.1, w: W - splitX - 0.8, h: 0.35,
    fontSize: 12, fontFace: FONT, color: GREEN, charSpacing: 4, margin: 0
  });

  slide.addText("Buduj. Testuj.", {
    x: splitX + 0.5, y: 1.55, w: W - splitX - 0.8, h: 0.85,
    fontSize: 48, fontFace: FONT, color: WHITE, margin: 0
  });
  slide.addText("Najlepiej na znajomych —\ni tak ci powiedzą prawdę.", {
    x: splitX + 0.5, y: 2.5, w: W - splitX - 0.8, h: 1.1,
    fontSize: 28, fontFace: FONT, color: GRAY, margin: 0
  });

  // Contact
  slide.addText("Jakub Bednarz", {
    x: splitX + 0.5, y: 4.0, w: 5.5, h: 0.55,
    fontSize: 28, fontFace: FONT, bold: true, color: WHITE, margin: 0
  });
  slide.addText([
    { text: "linkedin.com/in/jakubbednarz", options: { breakLine: true } },
    { text: "mmlc.pl" }
  ], {
    x: splitX + 0.5, y: 4.62, w: 5.5, h: 0.7,
    fontSize: 16, fontFace: FONT, color: GRAY, margin: 0
  });

  // QR code
  slide.addImage({
    path: img("QR-linkedin.jpeg"),
    x: splitX + 5.9, y: 3.95, w: 1.4, h: 1.4
  });

  // BRAVE badge
  slide.addShape(pres.shapes.RECTANGLE, {
    x: splitX + 0.5, y: H - 0.65, w: 0.6, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("BRAVE", {
    x: splitX + 0.5, y: H - 0.65, w: 0.6, h: 0.34,
    fontSize: 8.5, fontFace: FONT, bold: true, color: WHITE,
    align: "center", valign: "middle", margin: 0
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x: splitX + 1.1, y: H - 0.65, w: 0.95, h: 0.34,
    fill: { color: BG }, line: { color: WHITE, width: 1.5 }
  });
  slide.addText("AI COMMUNITY", {
    x: splitX + 1.1, y: H - 0.65, w: 0.95, h: 0.34,
    fontSize: 6.5, fontFace: FONT, color: WHITE, charSpacing: 1.5,
    align: "center", valign: "middle", margin: 0
  });
}

// ─── WRITE FILE ───────────────────────────────────────────────────────────────
pres.writeFile({ fileName: OUTPUT })
  .then(() => console.log("✅ Zapisano: " + OUTPUT))
  .catch(e  => { console.error("❌ Błąd:", e.message); process.exit(1); });
