const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "Diffie-Hellman Key Exchange within IKE";
pres.author = "College Project";

// ── PALETTE ──────────────────────────────────────────────────────────────────
const P = {
  navy:     "0D1B4B",
  blue:     "1A3A8F",
  accent:   "2E75B6",
  cyan:     "06B6D4",
  teal:     "0D9488",
  green:    "059669",
  ltgreen:  "DCFCE7",
  orange:   "D97706",
  ltorange: "FEF3C7",
  purple:   "7C3AED",
  ltpurple: "EDE9FE",
  red:      "DC2626",
  white:    "FFFFFF",
  offwhite: "F0F6FF",
  light:    "DBEAFE",
  mid:      "64748B",
  dark:     "1E293B",
  grey:     "F1F5F9",
};

// ── REUSABLE FACTORIES ────────────────────────────────────────────────────────
const mkShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.18 });

// Standard header band
function addHeader(s, title, slideNum, accentColor = P.cyan) {
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.9, fill: { color: P.navy }, line: { color: P.navy } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0.9, w: 10, h: 0.055, fill: { color: accentColor }, line: { color: accentColor } });
  s.addText(title, { x: 0.35, y: 0.05, w: 8.4, h: 0.8, fontSize: 26, bold: true, color: P.white, valign: "middle", fontFace: "Calibri" });
  s.addText(`${slideNum} / 8`, { x: 9.1, y: 0.2, w: 0.7, h: 0.45, fontSize: 10, color: P.mid, align: "right" });
}

// Footer
function addFooter(s, subtitle = "Diffie-Hellman within IKE  |  Network Security Project") {
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.42, w: 10, h: 0.205, fill: { color: P.navy }, line: { color: P.navy } });
  s.addText(subtitle, { x: 0.3, y: 5.43, w: 9.4, h: 0.18, fontSize: 8, color: P.mid, align: "left" });
}

// Card with left accent
function addCard(s, x, y, w, h, accentColor = P.accent) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: P.white }, shadow: mkShadow(), line: { color: "E2E8F0", width: 0.5 } });
  s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.06, h, fill: { color: accentColor }, line: { color: accentColor, width: 0 } });
}

// Image placeholder (dashed box)
function addImgBox(s, x, y, w, h, label) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: "EEF4FF" }, line: { color: P.accent, width: 1.2, dashType: "dash" } });
  s.addText("📷", { x, y: y + h * 0.15, w, h: h * 0.35, fontSize: 20, align: "center" });
  s.addText("[ INSERT IMAGE HERE ]", { x: x + 0.1, y: y + h * 0.48, w: w - 0.2, h: 0.28, fontSize: 9, bold: true, color: P.accent, align: "center" });
  s.addText(label, { x: x + 0.1, y: y + h * 0.66, w: w - 0.2, h: 0.5, fontSize: 8, color: P.mid, align: "center", italic: true });
}

// Bullet list helper — returns rich-text array
function bulletItems(items, color = P.dark, fontSize = 11.5) {
  return items.map((item, i) => ({
    text: item,
    options: {
      bullet: true,
      breakLine: i < items.length - 1,
      fontSize,
      color: item.startsWith("Step") ? P.blue : color,
      bold: item.startsWith("Step"),
      fontFace: "Calibri",
      paraSpaceAfter: 4,
    }
  }));
}

// Small chip label
function addChip(s, text, x, y, w = 1.8, color = P.teal) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.27, fill: { color: color, transparency: 85 }, line: { color: color, width: 0.8 } });
  s.addText(text, { x, y, w, h: 0.27, fontSize: 8.5, bold: true, color: color, align: "center", valign: "middle" });
}


// ════════════════════════════════════════════════════════════════════════════
// SLIDE 1 — TITLE SLIDE
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.navy };

  // Geometric accent panels
  s.addShape(pres.shapes.RECTANGLE, { x: 7.1, y: 0, w: 2.9, h: 5.625, fill: { color: P.blue, transparency: 65 }, line: { color: P.blue } });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.6, y: 0, w: 1.4, h: 5.625, fill: { color: P.accent, transparency: 72 }, line: { color: P.accent } });

  // Dot-grid decoration
  for (let r = 0; r < 4; r++) for (let c = 0; c < 3; c++) {
    s.addShape(pres.shapes.OVAL, { x: 7.3 + c * 0.45, y: 0.4 + r * 0.55, w: 0.1, h: 0.1, fill: { color: P.cyan, transparency: 45 }, line: { color: P.cyan } });
  }

  // College tag
  s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 0.75, w: 2.0, h: 0.3, fill: { color: P.cyan }, line: { color: P.cyan } });
  s.addText("COLLEGE PROJECT", { x: 0.45, y: 0.75, w: 2.0, h: 0.3, fontSize: 9, bold: true, color: P.navy, align: "center", valign: "middle", margin: 0 });

  // Main title
  s.addText("Diffie-Hellman", {
    x: 0.45, y: 1.15, w: 6.5, h: 0.85,
    fontSize: 46, bold: true, color: P.white, fontFace: "Calibri",
  });
  s.addText("Key Exchange", {
    x: 0.45, y: 1.92, w: 6.5, h: 0.72,
    fontSize: 46, bold: true, color: P.cyan, fontFace: "Calibri",
  });
  s.addText("within IKE (Internet Key Exchange)", {
    x: 0.45, y: 2.68, w: 6.5, h: 0.36,
    fontSize: 16, italic: true, color: "B0C4DE",
  });

  // Divider
  s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 3.13, w: 5.0, h: 0.045, fill: { color: P.cyan }, line: { color: P.cyan } });

  // Info rows
  const info = [
    ["Course :", "Network Security / Cryptography"],
    ["Subtitle:", "A Step-by-Step Implementation & Simulation"],
    ["Test Data:", "p = 23,  g = 5,  a = 6,  b = 15   →   Shared Key = 2"],
    ["Language:", "Python 3   |   IDE: VS Code"],
  ];
  info.forEach(([lbl, val], i) => {
    const y = 3.25 + i * 0.42;
    s.addText(lbl, { x: 0.45, y, w: 1.1, h: 0.35, fontSize: 10, bold: true, color: P.cyan });
    s.addText(val,  { x: 1.6,  y, w: 5.4, h: 0.35, fontSize: 10, color: "B0C4DE" });
  });

  // Image placeholder
  addImgBox(s, 7.05, 1.0, 2.6, 3.6, "Padlock / VPN tunnel\nor key exchange icon");

  addFooter(s);
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 2 — INTRODUCTION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "Introduction — Cryptography & Key Exchange", 2, P.cyan);
  addFooter(s);

  // Five icon-cards on left
  const cards = [
    ["🔐", P.accent,  "Cryptography",         "The science of securing information from unauthorized access"],
    ["❓", P.orange,  "Key Exchange Problem",  "How do two parties share a secret key over a public/insecure channel?"],
    ["🏛", P.purple,  "Diffie-Hellman (1976)", "First public key agreement protocol — Whitfield Diffie & Martin Hellman"],
    ["🌐", P.teal,    "Real-World Use",        "HTTPS, SSH, VPN, IPsec, Signal, TLS 1.3 — everywhere!"],
    ["🎯", P.green,   "Our Goal",              "Implement DH within an IKE simulation in Python 3"],
  ];

  cards.forEach(([icon, ac, title, desc], i) => {
    const y = 1.05 + i * 0.84;
    addCard(s, 0.3, y, 5.65, 0.74, ac);
    s.addText(icon, { x: 0.38, y: y + 0.16, w: 0.52, h: 0.44, fontSize: 18, align: "center" });
    s.addText(title, { x: 0.97, y: y + 0.1,  w: 4.9, h: 0.28, fontSize: 12, bold: true, color: ac, fontFace: "Calibri" });
    s.addText(desc,  { x: 0.97, y: y + 0.38, w: 4.9, h: 0.28, fontSize: 10, color: P.dark, fontFace: "Calibri" });
  });

  // Image placeholder
  addImgBox(s, 6.1, 1.05, 3.6, 4.1, "Alice and Bob\ncommunication diagram");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 3 — DIFFIE-HELLMAN OVERVIEW
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "Diffie-Hellman Overview", 3, P.teal);
  addFooter(s);

  // Key concept boxes — 2×3 grid
  const concepts = [
    ["p  (Prime)",      P.blue,   "A large prime number.\nPublicly known by both parties."],
    ["g  (Generator)",  P.teal,   "Primitive root of p.\nUsed as the base for exponentiation."],
    ["a, b  (Private)", P.purple, "Each party's secret number.\nNEVER shared over the network."],
    ["A, B  (Public)",  P.orange, "Computed from private keys.\nSafely exchanged publicly."],
    ["Shared Secret",   P.green,  "Computed independently.\nBoth sides get the SAME value."],
    ["Security",        P.red,    "Discrete Logarithm Problem.\nInfeasible to reverse for large p."],
  ];

  concepts.forEach(([title, color, desc], i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.28 + col * 3.15, y = 1.08 + row * 2.1;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 1.9, fill: { color: P.white }, shadow: mkShadow(), line: { color: "E2E8F0", width: 0.5 } });
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 0.42, fill: { color: color }, line: { color: color } });
    s.addText(title, { x: x + 0.1, y, w: 2.8, h: 0.42, fontSize: 13, bold: true, color: P.white, valign: "middle", fontFace: "Calibri" });
    s.addText(desc, { x: x + 0.12, y: y + 0.5, w: 2.76, h: 1.3, fontSize: 10.5, color: P.dark, valign: "top", fontFace: "Calibri", paraSpaceAfter: 4 });
  });

  // Image placeholder — right gutter
  addImgBox(s, 9.58, 1.08, 0.3, 4.0, "");  // tiny label-only
  // Actually use a proper side image placeholder
  // Reposition: overlay a wider box on right edge
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 5.06, w: 9.44, h: 0.26, fill: { color: P.ltpurple }, line: { color: P.purple, width: 0.6 } });
  s.addText("[ INSERT IMAGE HERE: DH Key Exchange Flow Diagram ]", {
    x: 0.28, y: 5.06, w: 9.44, h: 0.26, fontSize: 9, bold: true, italic: true, color: P.purple, align: "center", valign: "middle",
  });
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 4 — MATHEMATICAL WORKING
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "Mathematical Working — Dry Run with p=23, g=5, a=6, b=15", 4, P.purple);
  addFooter(s);

  // Formula steps — left column
  const steps = [
    { label: "Public Params", formula: "p = 23  (prime)     g = 5  (generator)", color: P.accent,  bg: "EEF4FF" },
    { label: "Alice → Public Key A", formula: "A  =  g^a mod p  =  5^6 mod 23  =  8",  color: P.blue,    bg: "E8EFFF" },
    { label: "Bob   → Public Key B", formula: "B  =  g^b mod p  =  5^15 mod 23  =  19", color: P.teal,   bg: "E8FFF6" },
    { label: "Key Exchange",  formula: "Alice sends A=8 to Bob   |   Bob sends B=19 to Alice", color: P.orange, bg: P.ltorange },
    { label: "Alice's Shared Secret", formula: "Shared  =  B^a mod p  =  19^6 mod 23  =  2",  color: P.purple, bg: P.ltpurple },
    { label: "Bob's   Shared Secret", formula: "Shared  =  A^b mod p  =  8^15 mod 23  =  2",  color: P.purple, bg: P.ltpurple },
  ];

  steps.forEach((st, i) => {
    const y = 1.0 + i * 0.67;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y, w: 6.3, h: 0.58, fill: { color: st.bg }, line: { color: "D1D5DB", width: 0.5 } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y, w: 0.06, h: 0.58, fill: { color: st.color }, line: { color: st.color } });
    s.addText(st.label, { x: 0.42, y: y + 0.04, w: 2.1, h: 0.24, fontSize: 9.5, bold: true, color: st.color, fontFace: "Calibri" });
    s.addText(st.formula, { x: 0.42, y: y + 0.28, w: 6.1, h: 0.26, fontSize: 11, bold: true, color: P.dark, fontFace: "Courier New" });
  });

  // Result banner
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 5.06, w: 6.3, h: 0.32, fill: { color: P.ltgreen }, line: { color: P.green, width: 1 } });
  s.addText("✔  BOTH independently computed Shared Key = 2  ✔", {
    x: 0.38, y: 5.06, w: 6.1, h: 0.32, fontSize: 11, bold: true, color: P.green, valign: "middle", fontFace: "Calibri",
  });

  // Dry run table — right side
  const tableData = [
    [{ text: "Step",    options: { bold: true, color: P.white, fill: { color: P.navy },   align: "center" } },
     { text: "Alice",   options: { bold: true, color: P.white, fill: { color: P.blue },   align: "center" } },
     { text: "Bob",     options: { bold: true, color: P.white, fill: { color: P.teal },   align: "center" } }],
    ["Private key",   "a = 6",    "b = 15"],
    ["Public key",    "A = 8",    "B = 19"],
    ["Receives",      "B = 19",   "A = 8"],
    ["Shared key",    "19⁶ mod 23","8¹⁵ mod 23"],
    ["Result  ✔",    "= 2",      "= 2"],
  ];
  s.addTable(tableData, {
    x: 6.75, y: 1.0, w: 3.0, h: 3.8,
    colW: [1.1, 0.95, 0.95],
    fontSize: 10.5, fontFace: "Calibri",
    border: { pt: 0.8, color: "D1D5DB" },
    fill: { color: P.white },
    color: P.dark,
    align: "center",
    valign: "middle",
    rowH: 0.55,
  });

  addImgBox(s, 6.75, 4.92, 3.0, 0.46, "[ INSERT IMAGE: Dry run table ]");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 5 — STEP-BY-STEP PROCESS
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "Step-by-Step Process", 5, P.orange);
  addFooter(s);

  const steps = [
    ["1", "Agree on Public Parameters",   "Both Alice and Bob publicly agree on prime p = 23 and generator g = 5. Known to all.", P.accent],
    ["2", "Choose Private Keys (secret)", "Alice secretly picks a = 6.  Bob secretly picks b = 15.  Never shared.", P.purple],
    ["3", "Compute Public Keys",          "Alice: A = g^a mod p = 8.    Bob: B = g^b mod p = 19.  Safe to share.", P.teal],
    ["4", "Exchange Public Keys",         "Alice sends A=8 to Bob.  Bob sends B=19 to Alice.  Over public network.", P.orange],
    ["5", "Compute Shared Secret",        "Alice: B^a mod p = 2.    Bob: A^b mod p = 2.  Both get the same result!", P.green],
    ["6", "Verify — Keys Match",          "Alice's shared key = Bob's shared key = 2.  Exchange verified!", P.blue],
    ["7", "Encrypted Communication",      "Use the shared key 2 as session key for all further encrypted data.", P.navy],
  ];

  steps.forEach(([num, title, desc, color], i) => {
    const col = i < 4 ? 0 : 1;
    const row = i < 4 ? i : i - 4;
    const x = col === 0 ? 0.28 : 5.0;
    const y = 1.05 + row * 1.1;
    const w = col === 0 ? 4.58 : 4.72;

    s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.96, fill: { color: P.white }, shadow: mkShadow(), line: { color: "E2E8F0", width: 0.5 } });
    // Number badge
    s.addShape(pres.shapes.OVAL, { x: x + 0.1, y: y + 0.26, w: 0.42, h: 0.42, fill: { color: color }, line: { color: color } });
    s.addText(num, { x: x + 0.1, y: y + 0.26, w: 0.42, h: 0.42, fontSize: 14, bold: true, color: P.white, align: "center", valign: "middle", margin: 0 });
    s.addText(title, { x: x + 0.62, y: y + 0.1,  w: w - 0.72, h: 0.3, fontSize: 11, bold: true, color: color, fontFace: "Calibri" });
    s.addText(desc,  { x: x + 0.62, y: y + 0.42, w: w - 0.72, h: 0.46, fontSize: 9.5, color: P.dark, fontFace: "Calibri" });
  });

  // Image placeholder in remaining space bottom-right
  addImgBox(s, 5.0, 5.05, 4.72, 0.4, "[ INSERT IMAGE: 7-step flow diagram ]");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 6 — IKE EXPLANATION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "IKE — Internet Key Exchange", 6, P.teal);
  addFooter(s);

  // Definition card
  addCard(s, 0.28, 1.05, 9.44, 0.65, P.teal);
  s.addText("IKE (Internet Key Exchange)", { x: 0.42, y: 1.1, w: 3.0, h: 0.26, fontSize: 12, bold: true, color: P.teal });
  s.addText("Protocol used in IPsec VPNs to negotiate, establish, and manage Security Associations (SAs) using Diffie-Hellman key exchange. Runs in two phases.", {
    x: 0.42, y: 1.35, w: 9.2, h: 0.28, fontSize: 10.5, color: P.dark,
  });

  // Phase 1 and Phase 2 panels side by side
  // Phase 1
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 1.85, w: 4.58, h: 2.85, fill: { color: "EEF4FF" }, line: { color: P.accent, width: 0.8 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 1.85, w: 4.58, h: 0.44, fill: { color: P.blue }, line: { color: P.blue } });
  s.addText("IKE PHASE 1  —  Secure Channel", { x: 0.38, y: 1.85, w: 4.38, h: 0.44, fontSize: 12, bold: true, color: P.white, valign: "middle" });
  s.addText("Goal: Establish ISAKMP SA (authenticated secure tunnel)", { x: 0.38, y: 2.35, w: 4.38, h: 0.28, fontSize: 10, bold: true, color: P.blue });
  const p1steps = ["1. Negotiate algorithms (AES, SHA, DH group)", "2. Perform Diffie-Hellman key exchange", "3. Authenticate peers (pre-shared key / cert)", "4. ISAKMP SA is now established"];
  p1steps.forEach((t, i) => s.addText("→  " + t, { x: 0.38, y: 2.68 + i * 0.46, w: 4.38, h: 0.4, fontSize: 10, color: P.dark }));

  // Phase 2
  s.addShape(pres.shapes.RECTANGLE, { x: 5.14, y: 1.85, w: 4.58, h: 2.85, fill: { color: "E8FFF6" }, line: { color: P.teal, width: 0.8 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.14, y: 1.85, w: 4.58, h: 0.44, fill: { color: P.teal }, line: { color: P.teal } });
  s.addText("IKE PHASE 2  —  Data Encryption", { x: 5.24, y: 1.85, w: 4.38, h: 0.44, fontSize: 12, bold: true, color: P.white, valign: "middle" });
  s.addText("Goal: Establish IPsec SA (data encryption tunnel)", { x: 5.24, y: 2.35, w: 4.38, h: 0.28, fontSize: 10, bold: true, color: P.teal });
  const p2steps = ["1. Negotiate IPsec parameters (AES-256, HMAC)", "2. Generate new session keys (PFS via DH)", "3. Create inbound / outbound IPsec SA", "4. Encrypted data tunnel is now ACTIVE"];
  p2steps.forEach((t, i) => s.addText("→  " + t, { x: 5.24, y: 2.68 + i * 0.46, w: 4.38, h: 0.4, fontSize: 10, color: P.dark }));

  // Arrow between phases
  s.addShape(pres.shapes.RECTANGLE, { x: 4.86, y: 3.2, w: 0.28, h: 0.04, fill: { color: P.orange }, line: { color: P.orange } });
  s.addText("→", { x: 4.76, y: 3.0, w: 0.48, h: 0.48, fontSize: 22, color: P.orange, align: "center" });

  // Use-cases strip
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 4.83, w: 9.44, h: 0.42, fill: { color: P.ltorange }, line: { color: P.orange, width: 0.8 } });
  s.addText("Used in:  Site-to-Site VPN  •  Remote Access VPN  •  Firewall Tunnels  •  IKEv2 (modern, mobile-ready)", {
    x: 0.38, y: 4.83, w: 9.24, h: 0.42, fontSize: 10.5, bold: true, color: P.orange, valign: "middle",
  });

  addImgBox(s, 0.28, 5.3, 9.44, 0.22, "[ INSERT IMAGE HERE: IKE Phase 1 and Phase 2 side-by-side diagram ]");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 7 — PYTHON IMPLEMENTATION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.offwhite };
  addHeader(s, "Python Implementation", 7, P.green);
  addFooter(s);

  // Code panel — left
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 1.05, w: 5.55, h: 4.15, fill: { color: "1E1E2E" }, shadow: mkShadow(), line: { color: "313244", width: 0.5 } });
  // Title bar
  s.addShape(pres.shapes.RECTANGLE, { x: 0.28, y: 1.05, w: 5.55, h: 0.35, fill: { color: "313244" }, line: { color: "313244" } });
  s.addShape(pres.shapes.OVAL, { x: 0.44, y: 1.14, w: 0.14, h: 0.14, fill: { color: "FF5F56" }, line: { color: "FF5F56" } });
  s.addShape(pres.shapes.OVAL, { x: 0.62, y: 1.14, w: 0.14, h: 0.14, fill: { color: "FFBD2E" }, line: { color: "FFBD2E" } });
  s.addShape(pres.shapes.OVAL, { x: 0.80, y: 1.14, w: 0.14, h: 0.14, fill: { color: "27C93F" }, line: { color: "27C93F" } });
  s.addText("dh_ike.py", { x: 1.2, y: 1.07, w: 3.5, h: 0.3, fontSize: 9, color: "94A3B8", align: "center" });

  const codeLines = [
    { t: "# Diffie-Hellman within IKE",              c: "6A9955" },
    { t: "import random",                             c: "C586C0" },
    { t: "",                                          c: "D4D4D4" },
    { t: "def generate_public_key(g, a, p):",        c: "DCDCAA" },
    { t: "    return pow(g, a, p)   # g^a mod p",    c: "9CDCFE" },
    { t: "",                                          c: "D4D4D4" },
    { t: "def compute_shared_key(pub, priv, p):",    c: "DCDCAA" },
    { t: "    return pow(pub, priv, p)",              c: "9CDCFE" },
    { t: "",                                          c: "D4D4D4" },
    { t: "p, g, a, b = 23, 5, 6, 15",               c: "B5CEA8" },
    { t: "A = generate_public_key(g, a, p)  # = 8", c: "4EC9B0" },
    { t: "B = generate_public_key(g, b, p)  # = 19",c: "4EC9B0" },
    { t: "",                                          c: "D4D4D4" },
    { t: "alice = compute_shared_key(B, a, p) # = 2",c: "C586C0" },
    { t: "bob   = compute_shared_key(A, b, p) # = 2",c: "C586C0" },
    { t: "",                                          c: "D4D4D4" },
    { t: 'print("Shared Key:", alice)  # 2',         c: "CE9178" },
    { t: 'print("Match:", alice==bob)  # True',      c: "CE9178" },
  ];
  codeLines.forEach((l, i) => {
    s.addText(l.t, { x: 0.36, y: 1.44 + i * 0.21, w: 5.4, h: 0.21, fontSize: 8.8, color: l.c, fontFace: "Courier New" });
  });

  // Functions list — right
  s.addText("Functions:", { x: 6.0, y: 1.08, w: 3.7, h: 0.34, fontSize: 13, bold: true, color: P.blue });
  const fns = [
    ["generate_public_key()",  "Computes A = g^a mod p  or  B = g^b mod p"],
    ["compute_shared_key()",   "Computes shared = pub^priv mod p"],
    ["ike_phase1()",           "Full DH simulation — Alice & Bob step-by-step"],
    ["ike_phase2()",           "IPsec SA tunnel setup using shared key"],
    ["dry_run()",              "Detailed step-by-step calculation printout"],
    ["security_info()",        "Explains the Discrete Logarithm security"],
    ["random_key_demo()",      "Runs DH with randomly generated private keys"],
  ];
  fns.forEach(([fn, desc], i) => {
    const y = 1.5 + i * 0.52;
    s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y, w: 3.7, h: 0.46, fill: { color: i % 2 === 0 ? "EEF4FF" : P.white }, line: { color: "E2E8F0", width: 0.5 } });
    s.addText(fn,   { x: 6.1, y: y + 0.04, w: 3.5, h: 0.22, fontSize: 9.5, bold: true, color: P.accent, fontFace: "Courier New" });
    s.addText(desc, { x: 6.1, y: y + 0.25, w: 3.5, h: 0.18, fontSize: 9, color: P.dark });
  });

  // Run command
  s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y: 5.16, w: 3.7, h: 0.28, fill: { color: "1E1E2E" }, line: { color: P.green, width: 0.8 } });
  s.addText("$ python  dh_ike.py", { x: 6.1, y: 5.16, w: 3.5, h: 0.28, fontSize: 11, color: P.green, fontFace: "Courier New", valign: "middle" });

  addImgBox(s, 0.28, 5.3, 5.55, 0.22, "[ INSERT IMAGE HERE: VS Code screenshot with output ]");
}

// ════════════════════════════════════════════════════════════════════════════
// SLIDE 8 — CONCLUSION
// ════════════════════════════════════════════════════════════════════════════
{
  const s = pres.addSlide();
  s.background = { color: P.navy };

  // Right panel
  s.addShape(pres.shapes.RECTANGLE, { x: 7.4, y: 0, w: 2.6, h: 5.625, fill: { color: P.blue, transparency: 68 }, line: { color: P.blue } });

  // Title
  s.addText("Conclusion", { x: 0.45, y: 0.22, w: 7, h: 0.72, fontSize: 34, bold: true, color: P.white, fontFace: "Calibri" });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 1.0, w: 4.5, h: 0.048, fill: { color: P.cyan }, line: { color: P.cyan } });

  const points = [
    ["✅", P.green,  "Successfully implemented Diffie-Hellman key exchange in Python 3"],
    ["✅", P.green,  "Verified: Alice's key = Bob's key = 2  (p=23, g=5, a=6, b=15)"],
    ["✅", P.cyan,   "Simulated IKE Phase 1 (ISAKMP SA) and Phase 2 (IPsec SA)"],
    ["🔒", P.orange, "Security: Discrete Logarithm Problem — impossible to break for large primes"],
    ["🌐", P.accent, "DH is the backbone of TLS, VPN, SSH, Signal, and HTTPS"],
    ["🚀", "B0C4DE", "Future: Use 2048-bit primes, add RSA authentication, build GUI"],
  ];

  points.forEach(([icon, color, text], i) => {
    const y = 1.1 + i * 0.64;
    s.addText(icon, { x: 0.38, y, w: 0.46, h: 0.52, fontSize: 18, align: "center", valign: "middle" });
    s.addText(text, { x: 0.9, y: y + 0.1, w: 6.35, h: 0.38, fontSize: 11.5, color, fontFace: "Calibri" });
  });

  // Thank you
  s.addShape(pres.shapes.RECTANGLE, { x: 0.38, y: 5.08, w: 6.88, h: 0.38, fill: { color: P.cyan, transparency: 20 }, line: { color: P.cyan } });
  s.addText("Thank you!   |   Questions?", { x: 0.38, y: 5.08, w: 6.88, h: 0.38, fontSize: 15, bold: true, color: P.white, align: "center", valign: "middle" });

  // Image placeholder
  addImgBox(s, 7.5, 1.05, 2.15, 3.9, "Program output\nscreenshot from\nVS Code terminal");

  addFooter(s);
}

// ── WRITE FILE ─────────────────────────────────────────────────────────────────
// Write the PPTX into the current workspace directory (cross-platform)
pres.writeFile({ fileName: "DH_IKE_Presentation.pptx" })
  .then(() => console.log("Done: DH_IKE_Presentation.pptx"))
  .catch(e => { console.error(e); process.exit(1); });