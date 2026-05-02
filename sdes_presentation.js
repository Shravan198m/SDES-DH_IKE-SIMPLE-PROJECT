const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "DES Block Cipher Simulation (S-DES)";

// ── PALETTE ──────────────────────────────────────────────────────────────────
const P = {
  navy:    "0D1B4B",   // dominant dark
  blue:    "1A3A8F",   // primary
  accent:  "3B82F6",   // bright blue
  cyan:    "06B6D4",   // highlight
  white:   "FFFFFF",
  offwhite:"F0F4FF",
  light:   "E8EFFE",
  mid:     "94A3B8",
  dark:    "1E293B",
  green:   "10B981",
  orange:  "F59E0B",
  red:     "EF4444",
};

const slide_W = 10;
const slide_H = 5.625;

// ── HELPERS ──────────────────────────────────────────────────────────────────
const mkShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.18 });

// Dark left-accent sidebar panel
function addCard(slide, x, y, w, h, accentColor = P.cyan) {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: P.white },
    shadow: mkShadow(),
    line: { color: "E2E8F0", width: 0.5 },
  });
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 0.06, h,
    fill: { color: accentColor },
    line: { color: accentColor, width: 0 },
  });
}

// Icon-circle badge
function addBadge(slide, label, x, y, color = P.accent) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: 0.42, h: 0.42, fill: { color: color } });
  slide.addText(label, {
    x, y: y + 0.03, w: 0.42, h: 0.38,
    fontSize: 13, bold: true, color: P.white, align: "center", valign: "middle", margin: 0,
  });
}

// Dashed image placeholder box
function addImagePlaceholder(slide, x, y, w, h, label = "[ INSERT IMAGE HERE ]") {
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w, h,
    fill: { color: "F0F4FF", transparency: 0 },
    line: { color: P.accent, width: 1.5, dashType: "dash" },
  });
  slide.addText(label, {
    x, y: y + h * 0.38, w, h: h * 0.25,
    fontSize: 10, color: P.accent, align: "center", bold: true, italic: true,
  });
  // Camera icon placeholder text
  slide.addText("📷", {
    x, y: y + h * 0.12, w, h: h * 0.3,
    fontSize: 22, align: "center",
  });
}

// Slide number footer
function addFooter(slide, num, title = "") {
  slide.addText(`S-DES Project  |  ${title}`, {
    x: 0.3, y: 5.35, w: 7.5, h: 0.2,
    fontSize: 8, color: P.mid, align: "left",
  });
  slide.addText(`${num} / 9`, {
    x: 9.2, y: 5.35, w: 0.6, h: 0.2,
    fontSize: 8, color: P.mid, align: "right",
  });
}

// Section chip for headings
function addChip(slide, text, x, y, w = 2.5, color = P.accent) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h: 0.3,
    fill: { color: color, transparency: 85 },
    line: { color: color, width: 1 },
    rectRadius: 0.06,
  });
  slide.addText(text, {
    x: x + 0.05, y, w: w - 0.1, h: 0.3,
    fontSize: 9, bold: true, color: color, align: "center", valign: "middle",
  });
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 1 — TITLE SLIDE
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.navy };

  // Diagonal accent shape top-right
  s.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 0, w: 2.8, h: 5.625, fill: { color: P.blue, transparency: 60 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.8, y: 0, w: 1.2, h: 5.625, fill: { color: P.accent, transparency: 70 } });

  // Decorative circuit-like dots
  for (let i = 0; i < 5; i++) {
    s.addShape(pres.shapes.OVAL, { x: 7.4 + i * 0.38, y: 0.3 + i * 0.55, w: 0.12, h: 0.12, fill: { color: P.cyan, transparency: 40 } });
  }

  // Title tag
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 0.8, w: 1.6, h: 0.32, fill: { color: P.cyan } });
  s.addText("COLLEGE PROJECT", { x: 0.5, y: 0.8, w: 1.6, h: 0.32, fontSize: 9, bold: true, color: P.navy, align: "center", valign: "middle", margin: 0 });

  // Main title
  s.addText("DES Block Cipher", {
    x: 0.5, y: 1.25, w: 6.5, h: 0.85,
    fontSize: 48, bold: true, color: P.white, fontFace: "Calibri",
  });
  s.addText("Simulation", {
    x: 0.5, y: 2.0, w: 6.5, h: 0.75,
    fontSize: 48, bold: true, color: P.cyan, fontFace: "Calibri",
  });
  s.addText("Simplified DES  (S-DES)", {
    x: 0.5, y: 2.72, w: 6.5, h: 0.38,
    fontSize: 18, color: P.light, italic: true,
  });

  // Divider line
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 3.18, w: 4.5, h: 0.04, fill: { color: P.cyan } });

  // Info row
  s.addText("Course: Network Security / Cryptography", {
    x: 0.5, y: 3.32, w: 6.5, h: 0.28, fontSize: 11, color: P.light,
  });
  s.addText("Key: 1010000010   |   Plaintext: 11010110   |   Ciphertext: 00111100", {
    x: 0.5, y: 3.62, w: 6.5, h: 0.28, fontSize: 11, color: P.cyan, bold: true,
  });
  s.addText("Language: Python 3   |   IDE: VS Code", {
    x: 0.5, y: 3.92, w: 6.5, h: 0.28, fontSize: 11, color: P.light,
  });

  // Image placeholder
  addImagePlaceholder(s, 7.05, 1.1, 2.6, 3.5, "[ DES Encryption Icon\nor Padlock Image ]");

  addFooter(s, 1, "Title");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 2 — INTRODUCTION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  // Left accent strip
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.blue } });

  // Header band
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("Introduction", { x: 0.4, y: 0, w: 6, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 2 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Left column — bullets
  const bullets = [
    ["🔐", "Cryptography", "The science of protecting information from unauthorized access"],
    ["🛡", "Why Encryption?", "Ensures confidentiality, integrity, and authenticity of data"],
    ["📦", "Block Cipher", "Encrypts data in fixed-size blocks — DES uses 64-bit blocks"],
    ["⚙", "DES Algorithm", "Data Encryption Standard — IBM, adopted by NIST in 1977"],
    ["🎓", "S-DES", "Simplified version of DES — designed for classroom learning"],
  ];

  bullets.forEach(([icon, title, desc], i) => {
    const y = 1.05 + i * 0.82;
    addCard(s, 0.35, y, 5.45, 0.72, P.accent);
    s.addText(icon, { x: 0.45, y: y + 0.15, w: 0.5, h: 0.42, fontSize: 18, align: "center" });
    s.addText(title, { x: 1.0, y: y + 0.08, w: 4.7, h: 0.28, fontSize: 12, bold: true, color: P.blue });
    s.addText(desc,  { x: 1.0, y: y + 0.35, w: 4.7, h: 0.28, fontSize: 10, color: P.dark });
  });

  // Right — image placeholder
  addImagePlaceholder(s, 5.95, 1.05, 3.75, 4.1, "[ Plaintext → Encryption\n→ Ciphertext Diagram ]");

  addFooter(s, 2, "Introduction");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 3 — WHAT IS S-DES?
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.cyan } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("What is S-DES?", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 3 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Comparison table
  const tableData = [
    [
      { text: "Feature", options: { bold: true, color: P.white, fill: { color: P.blue }, align: "center" } },
      { text: "Full DES", options: { bold: true, color: P.white, fill: { color: P.blue }, align: "center" } },
      { text: "S-DES", options: { bold: true, color: P.white, fill: { color: P.cyan }, align: "center" } },
    ],
    ["Block Size",   "64 bits",  "8 bits"],
    ["Key Size",     "56 bits",  "10 bits"],
    ["Sub-keys",     "16 (K1–K16)", "2 (K1, K2)"],
    ["Rounds",       "16 rounds", "2 rounds"],
    ["Purpose",      "Real security", "Education only"],
    ["Designer",     "IBM / NIST",  "Dr. E. Schaefer"],
  ];

  s.addTable(tableData, {
    x: 0.35, y: 1.0, w: 5.5, h: 4.3,
    colW: [1.8, 1.85, 1.85],
    border: { pt: 0.8, color: "D1D5DB" },
    fontSize: 11,
    fontFace: "Calibri",
    rowH: 0.55,
    align: "center",
    valign: "middle",
    fill: { color: P.white },
    color: P.dark,
  });

  // Right — key facts
  const facts = [
    ["📚", "Designed for Teaching", "Created by Dr. Schaefer to make DES concepts easy to learn"],
    ["🔑", "Two Subkeys", "K1 and K2 generated from a single 10-bit master key"],
    ["🔄", "Same Structure as DES", "IP → fk → SW → fk → IP⁻¹"],
  ];
  facts.forEach(([icon, title, desc], i) => {
    const y = 1.05 + i * 1.45;
    addCard(s, 6.0, y, 3.65, 1.25, P.cyan);
    s.addText(icon, { x: 6.1, y: y + 0.32, w: 0.55, h: 0.55, fontSize: 22, align: "center" });
    s.addText(title, { x: 6.7, y: y + 0.2, w: 2.8, h: 0.35, fontSize: 12, bold: true, color: P.blue });
    s.addText(desc,  { x: 6.7, y: y + 0.55, w: 2.8, h: 0.55, fontSize: 10, color: P.dark });
  });

  addFooter(s, 3, "What is S-DES?");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 4 — ARCHITECTURE
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.green } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("S-DES Architecture", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 4 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Flowchart steps
  const steps = [
    { label: "Plaintext (8-bit)", color: P.dark,  bg: "E0E7FF", y: 0.95 },
    { label: "IP  — Initial Permutation",          color: P.white, bg: P.blue,   y: 1.55 },
    { label: "fk  — Feistel Function (K1)",         color: P.white, bg: P.accent, y: 2.15 },
    { label: "SW — Switch Halves",                  color: P.white, bg: P.navy,   y: 2.75 },
    { label: "fk  — Feistel Function (K2)",         color: P.white, bg: P.accent, y: 3.35 },
    { label: "IP⁻¹ — Inverse Permutation",          color: P.white, bg: P.blue,   y: 3.95 },
    { label: "Ciphertext (8-bit)", color: P.dark,  bg: "DCFCE7", y: 4.55 },
  ];

  steps.forEach((st, i) => {
    const isIO = i === 0 || i === steps.length - 1;
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0.55, y: st.y, w: 4.5, h: 0.48,
      fill: { color: st.bg },
      shadow: isIO ? undefined : mkShadow(),
      line: { color: isIO ? "94A3B8" : st.bg, width: isIO ? 0.8 : 0 },
    });
    s.addText(st.label, {
      x: 0.55, y: st.y, w: 4.5, h: 0.48,
      fontSize: 13, bold: !isIO, color: st.color, align: "center", valign: "middle",
    });
    if (i < steps.length - 1) {
      s.addShape(pres.shapes.RECTANGLE, { x: 2.65, y: st.y + 0.48, w: 0.28, h: 0.12, fill: { color: P.mid } });
    }
  });

  // Key generation sidebar
  s.addShape(pres.shapes.RECTANGLE, { x: 5.35, y: 0.95, w: 0.04, h: 4.1, fill: { color: P.orange } });
  const kSteps = [
    { t: "10-bit Key",     y: 0.98 },
    { t: "P10 Permutation",y: 1.55 },
    { t: "Split + LS-1",   y: 2.12 },
    { t: "K1 = P8",        y: 2.69 },
    { t: "LS-2",           y: 3.26 },
    { t: "K2 = P8",        y: 3.83 },
  ];
  kSteps.forEach(k => {
    s.addShape(pres.shapes.RECTANGLE, { x: 5.45, y: k.y, w: 2.2, h: 0.42, fill: { color: "FEF3C7" }, line: { color: P.orange, width: 0.6 } });
    s.addText(k.t, { x: 5.45, y: k.y, w: 2.2, h: 0.42, fontSize: 10, bold: k.t.includes("K1") || k.t.includes("K2"), color: P.dark, align: "center", valign: "middle" });
    if (k.t !== "K2 = P8") {
      s.addShape(pres.shapes.RECTANGLE, { x: 5.97, y: k.y + 0.42, w: 0.18, h: 0.15, fill: { color: P.orange } });
    }
  });
  s.addText("KEY SCHEDULE", { x: 5.45, y: 4.45, w: 2.2, h: 0.28, fontSize: 9, bold: true, color: P.orange, align: "center" });

  // Arrows K1 → fk1, K2 → fk2
  s.addShape(pres.shapes.RECTANGLE, { x: 5.05, y: 2.26, w: 0.42, h: 0.04, fill: { color: P.orange } });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.05, y: 3.63, w: 0.42, h: 0.04, fill: { color: P.orange } });

  // Right image placeholder
  addImagePlaceholder(s, 7.75, 1.0, 1.9, 4.3, "[ Architecture\nFlowchart\nDiagram ]");

  addFooter(s, 4, "Architecture");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 5 — KEY GENERATION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.orange } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("Key Generation", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 5 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Step-by-step table
  const steps = [
    ["1", "10-bit Key",    "1010000010",  P.light,    P.blue],
    ["2", "After P10",     "1000001100",  "FEF3C7",   P.orange],
    ["3", "Split",         "L=10000  |  R=01100", "F0FDF4", P.green],
    ["4", "After LS-1",    "L=00001  |  R=11000", "F0FDF4", P.green],
    ["5", "K1 (after P8)", "10100100",    "D1FAE5",   P.green],
    ["6", "After LS-2",    "L=00100  |  R=00011", "FEF3C7", P.orange],
    ["7", "K2 (after P8)", "01000011",    "D1FAE5",   P.green],
  ];

  steps.forEach(([num, step, val, bg, ac], i) => {
    const y = 0.98 + i * 0.64;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 6.0, h: 0.54, fill: { color: bg }, line: { color: "E2E8F0", width: 0.5 } });
    // Number badge
    s.addShape(pres.shapes.OVAL, { x: 0.42, y: y + 0.1, w: 0.35, h: 0.35, fill: { color: ac } });
    s.addText(num, { x: 0.42, y: y + 0.1, w: 0.35, h: 0.35, fontSize: 11, bold: true, color: P.white, align: "center", valign: "middle", margin: 0 });
    s.addText(step, { x: 0.85, y: y + 0.08, w: 2.5, h: 0.38, fontSize: 11, bold: (num==="5"||num==="7"), color: P.dark });
    // Value in monospace box
    s.addShape(pres.shapes.RECTANGLE, { x: 3.45, y: y + 0.08, w: 2.8, h: 0.38, fill: { color: P.navy }, line: { color: P.navy, width: 0 } });
    s.addText(val, {
      x: 3.45, y: y + 0.08, w: 2.8, h: 0.38,
      fontSize: 12, bold: true, color: (num==="5"||num==="7") ? P.cyan : P.white, fontFace: "Consolas",
      align: "center", valign: "middle",
    });
  });

  // Image placeholder
  addImagePlaceholder(s, 6.5, 0.98, 3.15, 4.35, "[ Key Schedule Diagram:\nK1 & K2 branches ]");

  addFooter(s, 5, "Key Generation");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 6 — ENCRYPTION WORKING
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.accent } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("Encryption Working", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 6 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Dry run table
  const enc = [
    ["Step", "Operation", "Result", true],
    ["1",  "Plaintext (input)",       "11010110",  false],
    ["2",  "After IP",                "11011001",  false],
    ["3",  "fk with K1 → output",     "10101001",  false],
    ["4",  "After SW (swap halves)",   "10011010",  false],
    ["5",  "fk with K2 → output",     "01101010",  false],
    ["6",  "After IP⁻¹ = Ciphertext", "00111100",  false],
  ];

  enc.forEach(([step, op, res, isHdr], i) => {
    const y = 1.0 + i * 0.64;
    const bg = isHdr ? P.blue : (step === "6" ? "D1FAE5" : (i % 2 === 0 ? "EEF2FF" : P.white));
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 6.0, h: 0.55, fill: { color: bg }, line: { color: "E2E8F0", width: 0.5 } });
    s.addText(step, { x: 0.38, y, w: 0.5, h: 0.55, fontSize: isHdr ? 11 : 12, bold: true, color: isHdr ? P.white : P.mid, align: "center", valign: "middle" });
    s.addText(op,   { x: 0.92, y, w: 3.4, h: 0.55, fontSize: 11, bold: isHdr, color: isHdr ? P.white : P.dark, valign: "middle" });
    s.addText(res,  { x: 4.38, y, w: 1.9, h: 0.55, fontSize: 12, bold: isHdr || step === "6", color: isHdr ? P.white : (step === "6" ? P.green : P.blue), fontFace: isHdr ? "Calibri" : "Consolas", align: "center", valign: "middle" });
  });

  // Decryption note
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 5.1, w: 6.0, h: 0.32, fill: { color: "FEF3C7" }, line: { color: P.orange, width: 0.8 } });
  s.addText("Decryption:  Same steps but K2 is applied first, then K1  →  Recovers: 11010110  ✔", {
    x: 0.45, y: 5.1, w: 5.8, h: 0.32, fontSize: 10, bold: true, color: P.orange, valign: "middle",
  });

  // Image placeholder
  addImagePlaceholder(s, 6.5, 1.0, 3.15, 4.0, "[ Full Dry Run Table\nor Step-by-Step\nAnimation ]");

  addFooter(s, 6, "Encryption");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 7 — AVALANCHE EFFECT
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.red } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("Avalanche Effect", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 7 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Definition card
  addCard(s, 0.35, 1.0, 9.3, 0.68, P.red);
  s.addText("Definition:", { x: 0.5, y: 1.07, w: 1.3, h: 0.3, fontSize: 12, bold: true, color: P.red });
  s.addText("A small change in the input (even 1 bit) causes a significantly large change in the output.", {
    x: 1.8, y: 1.07, w: 7.7, h: 0.5, fontSize: 12, color: P.dark,
  });

  // Side-by-side comparison
  const compY = 1.85;
  // Original
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: compY, w: 4.3, h: 2.7, fill: { color: "EEF2FF" }, line: { color: P.accent, width: 0.8 } });
  s.addText("ORIGINAL", { x: 0.35, y: compY, w: 4.3, h: 0.4, fontSize: 12, bold: true, color: P.white, align: "center", valign: "middle", fill: { color: P.accent } });
  s.addText("Plaintext:", { x: 0.5, y: compY + 0.52, w: 1.3, h: 0.3, fontSize: 11, bold: true, color: P.dark });
  s.addText("1 1 0 1 0 1 1 0", { x: 1.8, y: compY + 0.5, w: 2.7, h: 0.34, fontSize: 14, bold: true, color: P.blue, fontFace: "Consolas" });
  s.addText("Ciphertext:", { x: 0.5, y: compY + 0.98, w: 1.5, h: 0.3, fontSize: 11, bold: true, color: P.dark });
  s.addText("0 0 1 1 1 1 0 0", { x: 1.8, y: compY + 0.96, w: 2.7, h: 0.34, fontSize: 14, bold: true, color: P.accent, fontFace: "Consolas" });

  // Modified
  s.addShape(pres.shapes.RECTANGLE, { x: 4.95, y: compY, w: 4.7, h: 2.7, fill: { color: "FFF7F7" }, line: { color: P.red, width: 0.8 } });
  s.addText("1 BIT FLIPPED", { x: 4.95, y: compY, w: 4.7, h: 0.4, fontSize: 12, bold: true, color: P.white, align: "center", valign: "middle", fill: { color: P.red } });
  s.addText("Plaintext:", { x: 5.1, y: compY + 0.52, w: 1.3, h: 0.3, fontSize: 11, bold: true, color: P.dark });

  // Highlight first bit changed
  s.addShape(pres.shapes.RECTANGLE, { x: 6.37, y: compY + 0.48, w: 0.28, h: 0.36, fill: { color: P.red, transparency: 30 }, line: { color: P.red, width: 1 } });
  s.addText("0 1 0 1 0 1 1 0", { x: 6.37, y: compY + 0.5, w: 2.7, h: 0.34, fontSize: 14, bold: true, color: P.dark, fontFace: "Consolas" });
  s.addText("↑ flipped", { x: 6.28, y: compY + 0.85, w: 1.0, h: 0.22, fontSize: 8, color: P.red, bold: true });

  s.addText("Ciphertext:", { x: 5.1, y: compY + 0.98, w: 1.5, h: 0.3, fontSize: 11, bold: true, color: P.dark });
  // Highlight changed bits in ciphertext
  s.addShape(pres.shapes.RECTANGLE, { x: 7.7, y: compY + 0.94, w: 0.28, h: 0.36, fill: { color: P.red, transparency: 30 }, line: { color: P.red, width: 1 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.1, y: compY + 0.94, w: 0.28, h: 0.36, fill: { color: P.red, transparency: 30 }, line: { color: P.red, width: 1 } });
  s.addText("0 0 1 1 1 0 1 0", { x: 6.37, y: compY + 0.96, w: 2.7, h: 0.34, fontSize: 14, bold: true, color: P.red, fontFace: "Consolas" });
  s.addText("2 bits changed  (25%)", { x: 5.1, y: compY + 1.38, w: 4.4, h: 0.3, fontSize: 11, bold: true, color: P.red });

  // Arrow between
  s.addShape(pres.shapes.RECTANGLE, { x: 4.65, y: compY + 1.0, w: 0.32, h: 0.04, fill: { color: P.orange } });
  s.addText("→", { x: 4.6, y: compY + 0.82, w: 0.4, h: 0.4, fontSize: 20, color: P.orange, align: "center" });

  // Bottom significance note
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 4.72, w: 9.3, h: 0.65, fill: { color: "D1FAE5" }, line: { color: P.green, width: 0.8 } });
  s.addText("Significance: Makes brute force & pattern attacks nearly impossible. Even 1 bit change hides all structure in the plaintext.", {
    x: 0.5, y: 4.72, w: 9.1, h: 0.65, fontSize: 11, color: P.dark, valign: "middle",
  });

  // Image placeholder
  addImagePlaceholder(s, 5.1, compY + 1.75, 4.5, 0.88, "[ Side-by-side comparison: arrows showing changed bits ]");

  addFooter(s, 7, "Avalanche Effect");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 8 — PYTHON IMPLEMENTATION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };

  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: P.green } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.18, y: 0, w: 9.82, h: 0.85, fill: { color: P.navy } });
  s.addText("Python Implementation", { x: 0.4, y: 0, w: 7, h: 0.85, fontSize: 28, bold: true, color: P.white, valign: "middle" });
  addChip(s, "Slide 8 / 9", 8.2, 0.27, 1.4, P.cyan);

  // Code block left
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.0, w: 5.5, h: 4.1, fill: { color: "1E1E2E" }, shadow: mkShadow() });
  // Code title bar
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.0, w: 5.5, h: 0.38, fill: { color: "313244" } });
  s.addShape(pres.shapes.OVAL, { x: 0.52, y: 1.1, w: 0.16, h: 0.16, fill: { color: "FF5F56" } });
  s.addShape(pres.shapes.OVAL, { x: 0.72, y: 1.1, w: 0.16, h: 0.16, fill: { color: "FFBD2E" } });
  s.addShape(pres.shapes.OVAL, { x: 0.92, y: 1.1, w: 0.16, h: 0.16, fill: { color: "27C93F" } });
  s.addText("sdes.py — Python 3", { x: 1.5, y: 1.04, w: 3.5, h: 0.3, fontSize: 9, color: "94A3B8", align: "center" });

  const codeLines = [
    { t: "# Key Generation",           c: "6A9955" },
    { t: "def generate_keys(key_str):", c: "DCDCAA" },
    { t: "    after_p10 = permute(key, P10)",    c: "9CDCFE" },
    { t: "    K1 = permute(ls1_l+ls1_r, P8)",    c: "9CDCFE" },
    { t: "    K2 = permute(ls2_l+ls2_r, P8)",    c: "9CDCFE" },
    { t: "    return K1, K2",           c: "C586C0" },
    { t: "",                            c: "D4D4D4" },
    { t: "# Encryption",               c: "6A9955" },
    { t: "def encrypt(pt_str, key_str):",        c: "DCDCAA" },
    { t: "    after_ip  = permute(pt, IP)",      c: "9CDCFE" },
    { t: "    after_fk1 = fk(after_ip, K1)",     c: "9CDCFE" },
    { t: "    after_sw  = switch(after_fk1)",    c: "9CDCFE" },
    { t: "    after_fk2 = fk(after_sw, K2)",     c: "9CDCFE" },
    { t: "    return permute(after_fk2, IP_I)",  c: "C586C0" },
  ];
  codeLines.forEach((l, i) => {
    s.addText(l.t, { x: 0.45, y: 1.42 + i * 0.255, w: 5.35, h: 0.255, fontSize: 9, color: l.c, fontFace: "Consolas" });
  });

  // Function list right
  const fns = [
    ["permute()", "Applies any permutation table to bits"],
    ["left_shift()", "Circular left shift for key schedule"],
    ["xor()", "XOR two equal-length bit arrays"],
    ["sbox_lookup()", "S-box row/col lookup → 2-bit output"],
    ["generate_keys()", "Produces K1 and K2 from 10-bit key"],
    ["fk()", "Full Feistel function (EP→XOR→SBox→P4)"],
    ["encrypt()", "IP → fk(K1) → SW → fk(K2) → IP⁻¹"],
    ["decrypt()", "IP → fk(K2) → SW → fk(K1) → IP⁻¹"],
  ];
  s.addText("Functions:", { x: 6.0, y: 1.05, w: 3.7, h: 0.35, fontSize: 13, bold: true, color: P.blue });
  fns.forEach(([fn, desc], i) => {
    const y = 1.45 + i * 0.5;
    s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y, w: 3.7, h: 0.45, fill: { color: i % 2 === 0 ? "EEF2FF" : P.white }, line: { color: "E2E8F0", width: 0.5 } });
    s.addText(fn,   { x: 6.08, y: y + 0.05, w: 1.5, h: 0.22, fontSize: 10, bold: true, color: P.accent, fontFace: "Consolas" });
    s.addText(desc, { x: 6.08, y: y + 0.24, w: 3.55, h: 0.2, fontSize: 9, color: P.dark });
  });

  // Run command
  s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y: 5.06, w: 3.7, h: 0.3, fill: { color: "1E1E2E" }, line: { color: P.green, width: 0.8 } });
  s.addText("$ python sdes.py", { x: 6.1, y: 5.06, w: 3.5, h: 0.3, fontSize: 11, color: P.green, fontFace: "Consolas", valign: "middle" });

  // Image placeholder
  addImagePlaceholder(s, 0.35, 5.18, 5.5, 0.32, "[ Add VS Code screenshot above this area ]");

  addFooter(s, 8, "Implementation");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 9 — CONCLUSION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.navy };

  // Right accent
  s.addShape(pres.shapes.RECTANGLE, { x: 7.5, y: 0, w: 2.5, h: 5.625, fill: { color: P.blue, transparency: 70 } });

  s.addText("Conclusion", { x: 0.5, y: 0.3, w: 7, h: 0.75, fontSize: 34, bold: true, color: P.white });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.1, w: 3.5, h: 0.05, fill: { color: P.cyan } });

  const conclusions = [
    ["✅", "Successfully implemented S-DES in Python 3", P.green],
    ["✅", "Key Generation: P10 → LS-1/LS-2 → P8 → K1 = 10100100, K2 = 01000011", P.green],
    ["✅", "Encryption verified: 11010110 → 00111100  (using K=1010000010)", P.cyan],
    ["✅", "Decryption verified: 00111100 → 11010110  ✔ Matches original", P.cyan],
    ["✅", "Avalanche Effect shown: 1 bit flip → 2 bits changed (25%)", P.orange],
    ["📚", "S-DES is the bridge to understanding full DES and AES", P.light],
    ["🚀", "Future: Extend to full DES — 16 rounds, 64-bit blocks", P.light],
  ];

  conclusions.forEach(([icon, text, color], i) => {
    const y = 1.22 + i * 0.59;
    s.addText(icon, { x: 0.4, y, w: 0.45, h: 0.48, fontSize: 16, align: "center", valign: "middle" });
    s.addText(text, { x: 0.9, y: y + 0.08, w: 6.45, h: 0.4, fontSize: 11, color, bold: color === P.cyan });
  });

  // Image placeholder
  addImagePlaceholder(s, 7.65, 1.1, 2.1, 3.8, "[ Output\nScreenshot\nfrom VS Code ]");

  // Thank you banner
  s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 5.05, w: 7.0, h: 0.42, fill: { color: P.cyan, transparency: 20 } });
  s.addText("Thank you!  •  Questions?", { x: 0.4, y: 5.05, w: 7.0, h: 0.42, fontSize: 15, bold: true, color: P.white, align: "center", valign: "middle" });

  addFooter(s, 9, "Conclusion");
}

// ── WRITE FILE ────────────────────────────────────────────────────────────────
pres.writeFile({ fileName: "SDES_Presentation.pptx" })
  .then(() => console.log("Done: SDES_Presentation.pptx"))
  .catch(e => { console.error(e); process.exit(1); });



 