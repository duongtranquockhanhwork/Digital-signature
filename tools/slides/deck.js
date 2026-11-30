// Build the final presentation deck: node deck.js  (then: python3 animate.py)
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const path = require("path");
const fa = require("react-icons/fa6");

const LOGO = path.join(__dirname, "tdtu_logo.png");     // 302 x 167, from the TDTU report template
const LOGO_RATIO = 302 / 167;
const SHOTS = path.resolve(__dirname, "../../BMTT_N05_G05_524H0005_523H0040_523H0189/screenshots");
const OUT = path.resolve(__dirname, "../../presentation/Presentation_SecureSign_N05_G05.pptx");

const THEME = {
  name: "SecureSign Ink",
  headFontFace: "Trebuchet MS",
  bodyFontFace: "Arial",
  colors: {
    dk1: "0B1B33", lt1: "FFFFFF", dk2: "16304F", lt2: "EAF1FB",
    accent1: "2DD4BF", accent2: "60A5FA", accent3: "F43F5E",
    accent4: "FBBF24", accent5: "A78BFA", accent6: "34D399",
    hlink: "2DD4BF", folHlink: "A78BFA",
  },
};
const HEX = { ink: "0B1B33", card: "13294A", card2: "1A3560", line: "2A4A78", muted: "9FB3CC", teal: "2DD4BF",
              blue: "60A5FA", rose: "F43F5E", amber: "FBBF24", violet: "A78BFA", green: "34D399", white: "FFFFFF" };

// ---------------------------------------------------------------- assets
async function iconPng(Icon, bg, fg = "FFFFFF", size = 256) {
  const inner = ReactDOMServer.renderToStaticMarkup(React.createElement(Icon, { size: size * 0.5, color: "#" + fg }));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}">
    <circle cx="${size / 2}" cy="${size / 2}" r="${size / 2}" fill="#${bg}"/>
    <g transform="translate(${size * 0.25},${size * 0.25})">${inner}</g></svg>`;
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
}
async function background(variant) {
  const glowA = variant === "title" ? 0.55 : 0.28, glowB = variant === "title" ? 0.45 : 0.18;
  let grid = "";
  for (let x = 0; x <= 1920; x += 64) grid += `<line x1="${x}" y1="0" x2="${x}" y2="1080" stroke="#1C3558" stroke-width="1" opacity="0.35"/>`;
  for (let y = 0; y <= 1080; y += 64) grid += `<line x1="0" y1="${y}" x2="1920" y2="${y}" stroke="#1C3558" stroke-width="1" opacity="0.35"/>`;
  const hex = "3b54bda8c4e241e1665e166c0f7015239638bae55a7751e09419c5086a1a9c96fb5b9d9101d54a10fc5fbf968c63187997c716520";
  let text = "";
  for (let i = 0; i < 9; i++) text += `<text x="${(i % 3) * 700 - 80}" y="${120 + i * 115}" font-family="Courier New" font-size="22" fill="#2DD4BF" opacity="0.045">${hex.slice(i * 5)}${hex}</text>`;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080">
    <defs>
      <radialGradient id="a" cx="88%" cy="8%" r="60%"><stop offset="0" stop-color="#2DD4BF" stop-opacity="${glowA}"/><stop offset="1" stop-color="#2DD4BF" stop-opacity="0"/></radialGradient>
      <radialGradient id="b" cx="5%" cy="100%" r="55%"><stop offset="0" stop-color="#A78BFA" stop-opacity="${glowB}"/><stop offset="1" stop-color="#A78BFA" stop-opacity="0"/></radialGradient>
    </defs>
    <rect width="1920" height="1080" fill="#0B1B33"/>${grid}${text}
    <rect width="1920" height="1080" fill="url(#a)"/><rect width="1920" height="1080" fill="url(#b)"/></svg>`;
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
}

// White rounded badge with the logo, so the blue/red logo stays readable on the dark theme.
async function logoBadge() {
  const lw = 604, lh = 334, pad = 44, W2 = lw + 2 * pad, H2 = lh + 2 * pad;
  const logo = await sharp(LOGO).resize(lw, lh, { kernel: "lanczos3" }).png().toBuffer();
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W2}" height="${H2}"><rect width="${W2}" height="${H2}" rx="56" fill="#ffffff"/></svg>`;
  const buf = await sharp(Buffer.from(svg)).composite([{ input: logo, left: pad, top: pad }]).png().toBuffer();
  return { data: "image/png;base64," + buf.toString("base64"), ratio: W2 / H2 };
}

// ---------------------------------------------------------------- helpers
const W = 13.333, H = 7.5;
let shapeCounter = 0;
// objectName "a<group>_<n>[_effect]": animate.py adds entrance animations by group order.
const nm = (group, effect = "float") => `a${String(group).padStart(2, "0")}_${++shapeCounter}_${effect}`;
const card = (slide, x, y, w, h, group, fill = HEX.card, line = HEX.line) =>
  slide.addShape("roundRect", { x, y, w, h, rectRadius: 0.14, fill: { color: fill }, line: { color: line, width: 1 },
    shadow: { type: "outer", color: "000000", opacity: 0.35, blur: 10, offset: 3, angle: 90 }, objectName: nm(group) });
const text = (slide, t, o) => slide.addText(t, Object.assign({ isTextBox: true, margin: 0, fontFace: "Arial", color: HEX.white, valign: "top" }, o));
function kicker(slide, label, color = HEX.teal) {
  text(slide, label, { x: 0.6, y: 0.38, w: 9, h: 0.3, fontSize: 12, bold: true, charSpacing: 3, color, objectName: nm(1, "fade") });
}

const NOTES = (() => { try { return require("./notes.json"); } catch { return {}; } })();
let slideNo = 0;
const notesFor = (fallback) => NOTES[String(++slideNo)] || fallback;

async function main() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "SecureSign Cloud - Digital Signatures in Practice";
  pres.author = "N05_G05";
  pres.company = "Ton Duc Thang University";
  const bgTitle = await background("title"), bgContent = await background("content");
  const BADGE = await logoBadge();

  pres.defineSlideMaster({
    title: "TITLE_DARK", background: { data: bgTitle },
  });
  pres.defineSlideMaster({
    title: "CONTENT_DARK", background: { data: bgContent },
    objects: [
      { image: { data: BADGE.data, x: 11.45, y: 0.32, w: 1.3, h: 1.3 / BADGE.ratio, altText: "Ton Duc Thang University logo" } },
      { text: { text: "SecureSign Cloud  ·  N05_G05  ·  Introduction to Information Security",
                options: { x: 0.6, y: 7.02, w: 8, h: 0.28, fontSize: 10, color: HEX.muted, margin: 0 } } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.7, w: 10.7, h: 0.85, fontSize: 34, bold: true,
                                  color: pres.SchemeColor.background1, fontFace: THEME.headFontFace, margin: 0, valign: "top", align: "left" },
                       text: "" } },
    ],
    slideNumber: { x: 12.2, y: 7.0, w: 0.55, h: 0.3, fontSize: 10, color: HEX.muted, align: "right" },
  });

  const I = {};
  const iconDefs = {
    sign: [fa.FaFileSignature, HEX.teal], key: [fa.FaKey, HEX.violet], shield: [fa.FaShieldHalved, HEX.teal],
    finger: [fa.FaFingerprint, HEX.blue], scale: [fa.FaScaleBalanced, HEX.amber], link: [fa.FaLink, HEX.teal],
    browser: [fa.FaLaptopCode, HEX.blue], server: [fa.FaServer, HEX.violet], db: [fa.FaDatabase, HEX.green],
    bug: [fa.FaBug, HEX.rose], user: [fa.FaUserSecret, HEX.rose], check: [fa.FaCheck, HEX.green], xmark: [fa.FaXmark, HEX.rose],
    lock: [fa.FaLock, HEX.violet], clock: [fa.FaClock, HEX.amber], send: [fa.FaPaperPlane, HEX.blue], pen: [fa.FaPenNib, HEX.rose],
    chain: [fa.FaChainBroken || fa.FaLinkSlash, HEX.rose], play: [fa.FaPlay, HEX.rose], users: [fa.FaUsers, HEX.teal],
    gavel: [fa.FaGavel, HEX.amber], wrench: [fa.FaScrewdriverWrench, HEX.amber], road: [fa.FaRoute, HEX.blue],
    question: [fa.FaCircleQuestion, HEX.teal], github: [fa.FaGithub, HEX.card2], cert: [fa.FaCertificate, HEX.teal],
  };
  for (const [k, [Icon, bg]] of Object.entries(iconDefs)) I[k] = await iconPng(Icon, bg, k === "github" ? "FFFFFF" : "0B1B33");
  const icon = (slide, k, x, y, s, group, effect = "zoom") => slide.addImage({ data: I[k], x, y, w: s, h: s, altText: k + " icon", objectName: nm(group, effect) });

  // ============================================================ 1. TITLE  (Speaker 1)
  pres.addSection({ title: "1 · Introduction (Vân Anh)" });
  let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "1 · Introduction (Vân Anh)" });
  s.addImage({ data: BADGE.data, x: 0.7, y: 0.45, w: 1.9, h: 1.9 / BADGE.ratio, altText: "Ton Duc Thang University logo", objectName: nm(1, "fade") });
  text(s, "FINAL DEMONSTRATION  ·  N05_G05", { x: 0.7, y: 1.75, w: 8, h: 0.3, fontSize: 12, bold: true, charSpacing: 3, color: HEX.teal, objectName: nm(1, "fade") });
  text(s, "SecureSign Cloud", { x: 0.7, y: 2.15, w: 7.6, h: 1.1, fontSize: 60, bold: true, fontFace: THEME.headFontFace, objectName: nm(2) });
  text(s, "Digital Signatures in Practice: RSA & ECC, the Role of Hash Functions and the Guarantee of Non-Repudiation",
       { x: 0.7, y: 3.3, w: 7.3, h: 1.0, fontSize: 19, color: "CFE0F5", objectName: nm(3) });
  const team = [["Triệu Ngọc Vân Anh", "524H0005"], ["Dương Trần Quốc Khánh", "523H0040"], ["Nguyễn Võ Thanh Tú", "523H0189"]];
  team.forEach(([n, id], i) => {
    card(s, 0.7 + i * 2.55, 4.6, 2.42, 1.0, 5 + i, HEX.card);
    text(s, n, { x: 0.85 + i * 2.55, y: 4.75, w: 2.2, h: 0.35, fontSize: 12.5, bold: true, objectName: nm(5 + i) });
    text(s, id, { x: 0.85 + i * 2.55, y: 5.13, w: 2.2, h: 0.3, fontSize: 12, color: HEX.teal, fontFace: "Courier New", objectName: nm(5 + i) });
  });
  text(s, "Group N05_G05  ·  Instructor: Ph.D. Huynh Ngoc Tu  ·  Ton Duc Thang University", { x: 0.7, y: 6.0, w: 7.5, h: 0.3, fontSize: 12, color: HEX.muted, objectName: nm(8, "fade") });
  // document + seal visual
  card(s, 9.0, 1.15, 3.3, 4.3, 4, "F7FAFF", "D6E2F2");
  s.addShape("roundRect", { x: 9.3, y: 1.45, w: 0.8, h: 0.42, rectRadius: 0.06, fill: { color: "E2464F" }, line: { color: "E2464F" }, objectName: nm(4) });
  text(s, "PDF", { x: 9.3, y: 1.5, w: 0.8, h: 0.32, fontSize: 13, bold: true, align: "center", objectName: nm(4) });
  [0, 1, 2, 3, 4, 5].forEach(i => s.addShape("roundRect", { x: 9.3, y: 2.15 + i * 0.36, w: i % 2 ? 2.2 : 2.7, h: 0.12, rectRadius: 0.05, fill: { color: "DCE6F3" }, line: { color: "DCE6F3" }, objectName: nm(4) }));
  text(s, "SHA-256  3839…67dd", { x: 9.3, y: 4.45, w: 2.7, h: 0.3, fontSize: 11, color: "5B6F8C", fontFace: "Courier New", objectName: nm(4) });
  icon(s, "cert", 11.35, 4.3, 1.35, 9, "zoom");
  icon(s, "check", 11.75, 4.7, 0.55, 9, "zoom");
  s.addNotes(notesFor("Speaker 1 – Vân Anh (~0:30). Greet, introduce the team and the topic."));

  // ============================================================ 2. PROBLEM
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "1 · Introduction (Vân Anh)" });
  kicker(s, "01  ·  WHY THIS PROJECT");
  s.addText("The math is fine. Implementations break.", { placeholder: "title" });
  const props = [["finger", "Integrity", "Any change to the PDF is detected"], ["key", "Authentication", "Proves who signed it"], ["scale", "Non-repudiation", "The signer cannot deny it later"]];
  props.forEach(([ic, t, d], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.95, 3.85, 1.9, 2 + i);
    icon(s, ic, x + 0.3, 2.2, 0.75, 2 + i);
    text(s, t, { x: x + 1.25, y: 2.28, w: 2.45, h: 0.4, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: nm(2 + i) });
    text(s, d, { x: x + 1.25, y: 2.75, w: 2.45, h: 0.8, fontSize: 14, color: "CFE0F5", objectName: nm(2 + i) });
  });
  text(s, "Real breaks came from the implementation, not from RSA or ECC:", { x: 0.6, y: 4.25, w: 12, h: 0.35, fontSize: 16, color: HEX.muted, objectName: nm(5, "fade") });
  const fails = [["bug", "Sony PS3 (2010)", "ECDSA nonce reused → private key leaked"], ["pen", "Textbook RSA", "sign(a)·sign(b) = sign(a·b) without padding"], ["chain", "Editable logs", "whoever runs the database rewrites history"]];
  fails.forEach(([ic, t, d], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 4.8, 3.85, 1.65, 6 + i, "2A1830", "5A2A45");
    icon(s, ic, x + 0.3, 5.05, 0.6, 6 + i);
    text(s, t, { x: x + 1.1, y: 5.05, w: 2.6, h: 0.35, fontSize: 16, bold: true, color: "FFC4CF", objectName: nm(6 + i) });
    text(s, d, { x: x + 1.1, y: 5.45, w: 2.6, h: 0.8, fontSize: 13, color: "E8C9D3", objectName: nm(6 + i) });
  });
  s.addNotes(notesFor("Speaker 1 – Vân Anh (~0:45). Three properties; three real failures; thesis from the midterm."));

  // ============================================================ 3. ARCHITECTURE
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "1 · Introduction (Vân Anh)" });
  kicker(s, "02  ·  WHAT WE BUILT");
  s.addText("SecureSign Cloud at a glance", { placeholder: "title" });
  const tiers = [
    ["browser", "Browser", HEX.blue, ["Generates RSA-PSS / ECDSA keys", "Private key encrypted: PBKDF2 → AES-256-GCM", "Signs SHA-256(PDF) locally"]],
    ["server", "FastAPI server", HEX.violet, ["Proof-of-possession for every key", "Re-verifies every signature", "Argon2id · CSRF · rate limit · CSP"]],
    ["db", "Evidence store", HEX.green, ["Public keys, documents, audit", "Signed receipts in a hash chain", "PostgreSQL / SQLite"]],
  ];
  tiers.forEach(([ic, t, col, items], i) => {
    const x = 0.6 + i * 4.25;
    card(s, x, 1.95, 3.75, 3.2, 2 + i * 2);
    icon(s, ic, x + 0.3, 2.2, 0.8, 2 + i * 2);
    text(s, t, { x: x + 1.25, y: 2.38, w: 2.4, h: 0.45, fontSize: 19, bold: true, color: col, fontFace: THEME.headFontFace, objectName: nm(2 + i * 2) });
    text(s, items.map((it, k) => ({ text: it, options: { bullet: { indent: 14 }, breakLine: k < items.length - 1 } })),
         { x: x + 0.3, y: 3.3, w: 3.25, h: 1.7, fontSize: 14, color: "DDE8F6", paraSpaceAfter: 8, objectName: nm(2 + i * 2) });
    if (i < 2) s.addShape("rightArrow", { x: x + 3.82, y: 3.3, w: 0.36, h: 0.45, fill: { color: HEX.teal }, line: { color: HEX.teal }, objectName: nm(3 + i * 2, "wipe") });
  });
  const stats = [["0", "private keys stored on the server"], ["2", "algorithms: RSA-PSS & ECDSA P-256"], ["310k", "PBKDF2 iterations per key file"], ["21", "automated tests, all passing"]];
  stats.forEach(([n, l], i) => {
    const x = 0.6 + i * 3.1;
    text(s, n, { x, y: 5.4, w: 2.9, h: 0.75, fontSize: 40, bold: true, color: HEX.teal, fontFace: THEME.headFontFace, objectName: nm(8 + i) });
    text(s, l, { x, y: 6.15, w: 2.8, h: 0.5, fontSize: 13, color: HEX.muted, objectName: nm(8 + i) });
  });
  s.addNotes(notesFor("Speaker 1 – Vân Anh (~0:50). Three tiers; private key never leaves the browser."));

  // ============================================================ 4. RSA vs ECDSA
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "1 · Introduction (Vân Anh)" });
  kicker(s, "03  ·  RSA AND ECC, SIDE BY SIDE");
  s.addText("Two algorithms, one hash: SHA-256", { placeholder: "title" });
  card(s, 0.6, 1.95, 6.0, 4.6, 2);
  text(s, "Signature size", { x: 0.9, y: 2.2, w: 5.4, h: 0.4, fontSize: 18, bold: true, fontFace: THEME.headFontFace, objectName: nm(2) });
  text(s, "bytes per signature on the same PDF", { x: 0.9, y: 2.6, w: 5.4, h: 0.3, fontSize: 13, color: HEX.muted, objectName: nm(2) });
  [["RSA-PSS 2048", 256, HEX.violet, "256 B"], ["ECDSA P-256", 72, HEX.teal, "≈72 B"]].forEach(([lab, v, col, val], i) => {
    const y = 3.35 + i * 1.45, full = 4.0;
    text(s, lab, { x: 0.9, y, w: 3, h: 0.35, fontSize: 15, bold: true, color: col, objectName: nm(3 + i, "fade") });
    s.addShape("roundRect", { x: 0.9, y: y + 0.45, w: full, h: 0.55, rectRadius: 0.1, fill: { color: "0A1426" }, line: { color: HEX.line }, objectName: nm(3 + i, "fade") });
    s.addShape("roundRect", { x: 0.9, y: y + 0.45, w: Math.max(0.3, full * v / 256), h: 0.55, rectRadius: 0.1, fill: { color: col }, line: { color: col }, objectName: nm(3 + i, "wipe") });
    text(s, val, { x: 5.05, y: y + 0.5, w: 1.3, h: 0.45, fontSize: 18, bold: true, color: col, objectName: nm(3 + i, "fade") });
  });
  text(s, "ECDSA: ~3.5× smaller signature, stronger security level", { x: 0.9, y: 6.0, w: 5.4, h: 0.35, fontSize: 13, italic: true, color: HEX.teal, objectName: nm(5, "fade") });
  const rows = [["Key size", "2048-bit", "256-bit"], ["Security level", "≈112-bit", "≈128-bit"], ["Signature", "256 bytes", "≈72 bytes (DER)"], ["Randomness", "random PSS salt", "fresh nonce k"]];
  card(s, 7.0, 1.95, 5.7, 4.6, 6);
  text(s, "RSA-PSS", { x: 9.1, y: 2.2, w: 1.7, h: 0.4, fontSize: 17, bold: true, color: HEX.violet, objectName: nm(6) });
  text(s, "ECDSA P-256", { x: 10.85, y: 2.2, w: 1.75, h: 0.4, fontSize: 17, bold: true, color: HEX.teal, objectName: nm(6) });
  rows.forEach(([a, b, c], i) => {
    const y = 2.8 + i * 0.72;
    text(s, a, { x: 7.3, y, w: 1.75, h: 0.5, fontSize: 14, bold: true, color: HEX.muted, objectName: nm(7 + i) });
    text(s, b, { x: 9.1, y, w: 1.7, h: 0.5, fontSize: 14, objectName: nm(7 + i) });
    text(s, c, { x: 10.85, y, w: 1.75, h: 0.5, fontSize: 14, objectName: nm(7 + i) });
  });
  text(s, "The algorithm is fixed by the registered key, never chosen by the client.", { x: 7.3, y: 5.75, w: 5.2, h: 0.6, fontSize: 13, italic: true, color: HEX.teal, objectName: nm(11, "fade") });
  s.addNotes(notesFor("Speaker 1 – Vân Anh (~0:55). Compare RSA-PSS and ECDSA, then hand over to Khánh."));

  // ============================================================ 5. WORKFLOW  (Speaker 2)
  pres.addSection({ title: "2 · Demo & attacks (Khánh)" });
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "2 · Demo & attacks (Khánh)" });
  kicker(s, "04  ·  HOW A SIGNATURE IS MADE");
  s.addText("From key pair to verified document", { placeholder: "title" });
  const steps = [["key", "Create key", "in the browser; private key encrypted"], ["shield", "Prove possession", "sign a one-time server challenge"],
                 ["sign", "Sign the PDF", "SHA-256 → RSA-PSS / ECDSA → .sig"], ["server", "Server re-verifies", "then issues a signed receipt"], ["send", "Deliver & verify", "only sender and recipient see it"]];
  steps.forEach(([ic, t, d], i) => {
    const x = 0.6 + i * 2.5;
    card(s, x, 2.1, 2.25, 3.1, 2 + i);
    text(s, String(i + 1).padStart(2, "0"), { x: x + 0.25, y: 2.3, w: 1, h: 0.4, fontSize: 14, bold: true, color: HEX.muted, fontFace: "Courier New", objectName: nm(2 + i) });
    icon(s, ic, x + 0.72, 2.75, 0.8, 2 + i);
    text(s, t, { x: x + 0.15, y: 3.75, w: 1.95, h: 0.45, fontSize: 16, bold: true, align: "center", objectName: nm(2 + i) });
    text(s, d, { x: x + 0.15, y: 4.25, w: 1.95, h: 0.8, fontSize: 13, color: "CFE0F5", align: "center", objectName: nm(2 + i) });
  });
  s.addShape("roundRect", { x: 4.65, y: 5.7, w: 4.0, h: 0.75, rectRadius: 0.37, fill: { color: HEX.rose }, line: { color: HEX.rose }, objectName: nm(8, "zoom") });
  icon(s, "play", 4.8, 5.8, 0.55, 8, "zoom");
  text(s, "LIVE DEMO", { x: 5.5, y: 5.86, w: 3, h: 0.45, fontSize: 22, bold: true, charSpacing: 4, objectName: nm(8, "zoom") });
  s.addNotes(notesFor("Speaker 2 – Khánh (~0:40). Walk the five steps, then switch to the browser for the live demo."));

  // ============================================================ 6. LIVE DEMO backdrop
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "2 · Demo & attacks (Khánh)" });
  kicker(s, "05  ·  LIVE DEMO", HEX.rose);
  s.addText("Alice signs, Bob verifies, Eve edits", { placeholder: "title" });
  const demo = [["check", "Alice signs contract-demo.pdf", "RSA-PSS in the browser, receipt #n"], ["check", "Alice sends it to Bob", "server re-verifies before delivery"],
                ["check", "Bob verifies: VALID", "and trusts Alice's key fingerprint"], ["xmark", "Eve: 1,000 → 9,000 USD", "same .sig → INVALID"]];
  demo.forEach(([ic, t, d], i) => {
    const y = 1.95 + i * 1.15;
    card(s, 0.6, y, 4.9, 0.98, 2 + i);
    icon(s, ic, 0.8, y + 0.2, 0.58, 2 + i);
    text(s, t, { x: 1.6, y: y + 0.14, w: 3.75, h: 0.38, fontSize: 15, bold: true, objectName: nm(2 + i) });
    text(s, d, { x: 1.6, y: y + 0.52, w: 3.75, h: 0.35, fontSize: 13, color: HEX.muted, objectName: nm(2 + i) });
  });
  s.addShape("roundRect", { x: 5.85, y: 1.9, w: 6.9, h: 4.55, rectRadius: 0.12, fill: { color: "FFFFFF" }, line: { color: "D6E2F2" },
    shadow: { type: "outer", color: "000000", opacity: 0.45, blur: 14, offset: 4, angle: 90 }, objectName: nm(6) });
  s.addImage({ path: path.join(SHOTS, "fig04_sign.png"), altText: "SecureSign signing page after Alice signed the contract, with algorithm, signature size and receipt number", x: 6.0, y: 2.05, w: 6.6, h: 4.25, sizing: { type: "contain", w: 6.6, h: 4.25 }, objectName: nm(6) });
  text(s, "Backup if the live demo fails: screenshots in the report, Figures 4.2–4.11", { x: 5.85, y: 6.55, w: 6.9, h: 0.3, fontSize: 11, italic: true, color: HEX.muted, objectName: nm(7, "fade") });
  s.addNotes(notesFor("Speaker 2 – Khánh (~1:40). Live demo in two browser windows. If anything fails, stay on this slide and narrate the screenshot."));

  // ============================================================ 7. ATTACKS 1 & 2
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "2 · Demo & attacks (Khánh)" });
  kicker(s, "06  ·  ATTACKS 1 & 2", HEX.rose);
  s.addText("Tampering and key substitution", { placeholder: "title" });
  const attackCol = (x, g, ic, title, stepsA, defense) => {
    card(s, x, 1.95, 5.95, 4.75, g);
    icon(s, ic, x + 0.3, 2.2, 0.7, g);
    text(s, title, { x: x + 1.2, y: 2.3, w: 4.5, h: 0.5, fontSize: 19, bold: true, fontFace: THEME.headFontFace, objectName: nm(g) });
    stepsA.forEach((t, i) => {
      s.addShape("roundRect", { x: x + 0.3, y: 3.15 + i * 0.62, w: 5.35, h: 0.5, rectRadius: 0.08, fill: { color: "2A1830" }, line: { color: "5A2A45" }, objectName: nm(g + 1 + i) });
      text(s, `${i + 1}.  ${t}`, { x: x + 0.45, y: 3.24 + i * 0.62, w: 5.1, h: 0.35, fontSize: 14, color: "FFD3DB", objectName: nm(g + 1 + i) });
    });
    s.addShape("roundRect", { x: x + 0.3, y: 5.15, w: 5.35, h: 1.3, rectRadius: 0.1, fill: { color: "0F3B3A" }, line: { color: HEX.teal }, objectName: nm(g + 4, "zoom") });
    icon(s, "shield", x + 0.5, 5.4, 0.6, g + 4);
    text(s, defense, { x: x + 1.3, y: 5.3, w: 4.2, h: 1.05, fontSize: 14, color: "CFFAF1", valign: "middle", objectName: nm(g + 4, "zoom") });
  };
  attackCol(0.6, 2, "pen", "Attack 1 · Tampering", ["Eve intercepts the signed contract", "Changes 1,000 USD → 9,000 USD", "Forwards it with Alice's original .sig"],
            "REJECTED: SHA-256 of the edited PDF no longer matches what Alice signed; Eve cannot re-sign without Alice's key.");
  attackCol(6.75, 7, "user", "Attack 2 · Key substitution", ["Eve copies Alice's public key", "Registers it under her own account", "Answers the challenge with her own key"],
            "REJECTED: proof-of-possession fails (400) and the fingerprint already belongs to Alice (409).");
  s.addNotes(notesFor("Speaker 2 – Khánh (~1:10). Explain both attacks with the cards, then hand over to Tú."));

  // ============================================================ 8. NON-REPUDIATION  (Speaker 3)
  pres.addSection({ title: "3 · Non-repudiation & wrap-up (Tú)" });
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "3 · Non-repudiation & wrap-up (Tú)" });
  kicker(s, "07  ·  NON-REPUDIATION", HEX.amber);
  s.addText("Every event becomes a signed, chained receipt", { placeholder: "title" });
  const blocks = [["#1", "KEY_REGISTERED", "33b1…6dd"], ["#2", "PDF_SIGNED", "3b54…66c"], ["#3", "DOCUMENT_SENT", "9c14…c3c"], ["#4", "DOCUMENT_VERIFIED", "887f…580"]];
  blocks.forEach(([n, ev, h], i) => {
    const x = 0.6 + i * 3.15;
    card(s, x, 2.0, 2.7, 2.15, 2 + i * 2, HEX.card2);
    text(s, n, { x: x + 0.22, y: 2.15, w: 1, h: 0.45, fontSize: 22, bold: true, color: HEX.amber, fontFace: THEME.headFontFace, objectName: nm(2 + i * 2) });
    text(s, ev, { x: x + 0.22, y: 2.65, w: 2.35, h: 0.35, fontSize: 13, bold: true, objectName: nm(2 + i * 2) });
    text(s, "prev_hash ← #" + i, { x: x + 0.22, y: 3.05, w: 2.35, h: 0.3, fontSize: 11, color: HEX.muted, fontFace: "Courier New", objectName: nm(2 + i * 2) });
    text(s, "hash " + h, { x: x + 0.22, y: 3.35, w: 2.35, h: 0.3, fontSize: 11, color: HEX.teal, fontFace: "Courier New", objectName: nm(2 + i * 2) });
    text(s, "✓ server ECDSA signature", { x: x + 0.22, y: 3.68, w: 2.35, h: 0.3, fontSize: 11, color: HEX.green, objectName: nm(2 + i * 2) });
    if (i < 3) icon(s, "link", x + 2.73, 2.83, 0.4, 3 + i * 2, "zoom");
  });
  const proof = [["sign", "WHO", "the PDF signature"], ["clock", "WHAT & WHEN", "the server-signed receipt"], ["link", "UNCHANGED HISTORY", "the SHA-256 hash chain"]];
  proof.forEach(([ic, t, d], i) => {
    const x = 0.6 + i * 4.15;
    icon(s, ic, x, 4.75, 0.7, 10 + i);
    text(s, t, { x: x + 0.9, y: 4.75, w: 3.1, h: 0.35, fontSize: 16, bold: true, color: HEX.amber, objectName: nm(10 + i) });
    text(s, d, { x: x + 0.9, y: 5.12, w: 3.1, h: 0.35, fontSize: 14, color: "DDE8F6", objectName: nm(10 + i) });
  });
  text(s, "Live: Bob checks his receipt  ·  admin runs the integrity check  ·  offline: demos/verify_receipt.py", { x: 0.6, y: 6.15, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: HEX.teal, objectName: nm(13, "fade") });
  s.addNotes(notesFor("Speaker 3 – Tú (~1:20). Explain the chain, then a short live check of a receipt and the admin integrity check."));

  // ============================================================ 9. ATTACKS 3 & 4
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "3 · Non-repudiation & wrap-up (Tú)" });
  kicker(s, "08  ·  ATTACKS 3 & 4", HEX.rose);
  s.addText("Denying a signature, and reusing a nonce", { placeholder: "title" });
  card(s, 0.6, 1.95, 6.2, 4.75, 2);
  icon(s, "gavel", 0.9, 2.2, 0.7, 2);
  text(s, "Attack 3 · Repudiation & log tampering", { x: 1.8, y: 2.32, w: 4.9, h: 0.45, fontSize: 18, bold: true, fontFace: THEME.headFontFace, objectName: nm(2) });
  const rep = [["Alice shows a receipt dated a week later", "Not signed by the SecureSign key → rejected"], ["Insider edits entry #2 in the database", "SHA-256 ≠ entry_hash → broken at #2"],
               ["Insider recomputes every hash", "Server signature invalid → still detected"]];
  rep.forEach(([a, r], i) => {
    const y = 3.05 + i * 1.18;
    text(s, a, { x: 0.95, y, w: 5.6, h: 0.35, fontSize: 14, color: "FFD3DB", objectName: nm(3 + i) });
    icon(s, "check", 0.95, y + 0.43, 0.38, 3 + i);
    text(s, r, { x: 1.45, y: y + 0.45, w: 5.1, h: 0.35, fontSize: 14, bold: true, color: "CFFAF1", objectName: nm(3 + i) });
  });
  card(s, 7.1, 1.95, 5.6, 4.75, 6);
  icon(s, "bug", 7.4, 2.2, 0.7, 6);
  text(s, "Attack 4 · ECDSA nonce reuse", { x: 8.3, y: 2.32, w: 4.2, h: 0.45, fontSize: 18, bold: true, fontFace: THEME.headFontFace, objectName: nm(6) });
  text(s, "same k  ⇒  same r in two signatures", { x: 7.4, y: 3.05, w: 5.1, h: 0.35, fontSize: 14, color: "FFD3DB", objectName: nm(7) });
  s.addShape("roundRect", { x: 7.4, y: 3.5, w: 5.0, h: 1.0, rectRadius: 0.08, fill: { color: "0A1426" }, line: { color: HEX.line }, objectName: nm(8) });
  text(s, [{ text: "k = (h1 − h2) / (s1 − s2)  mod n", options: { breakLine: true } }, { text: "d = (s1·k − h1) / r        mod n" }],
       { x: 7.6, y: 3.64, w: 4.7, h: 0.75, fontSize: 15, color: HEX.amber, fontFace: "Courier New", objectName: nm(8) });
  text(s, "→ private key from two public signatures (Sony PS3, 2010)", { x: 7.4, y: 4.7, w: 5.1, h: 0.35, fontSize: 13, color: HEX.muted, objectName: nm(9) });
  s.addShape("roundRect", { x: 7.4, y: 5.35, w: 5.0, h: 1.05, rectRadius: 0.1, fill: { color: "0F3B3A" }, line: { color: HEX.teal }, objectName: nm(10, "zoom") });
  text(s, "SecureSign: Web Crypto draws a fresh secret k for every signature → r always differs → no key recovery",
       { x: 7.6, y: 5.45, w: 4.65, h: 0.85, fontSize: 13, color: "CFFAF1", valign: "middle", objectName: nm(10, "zoom") });
  s.addNotes(notesFor("Speaker 3 – Tú (~1:00). Three repudiation attempts and why nonce reuse does not apply."));

  // ============================================================ 10. FIXES & LIMITS
  s = pres.addSlide({ masterName: "CONTENT_DARK", sectionTitle: "3 · Non-repudiation & wrap-up (Tú)" });
  kicker(s, "09  ·  HARDENING", HEX.amber);
  s.addText("Three bugs we found and fixed", { placeholder: "title" });
  const fixes = [["X-Forwarded-For spoofing", "A new fake IP per request bypassed the login rate limit", "Trust XFF only behind Caddy / Vercel → 10 tries, then 429"],
                 ["Login timing leak", "Unknown emails answered faster: account enumeration", "Always run one Argon2 check (dummy hash)"],
                 ["PostgreSQL start-up crash", "Missing import in the advisory-lock code", "Fixed; every production deployment starts again"]];
  fixes.forEach(([t, b, a], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.95, 3.85, 3.1, 2 + i);
    icon(s, "wrench", x + 0.3, 2.2, 0.65, 2 + i);
    text(s, t, { x: x + 1.1, y: 2.25, w: 2.6, h: 0.65, fontSize: 16, bold: true, objectName: nm(2 + i) });
    text(s, "Before: " + b, { x: x + 0.3, y: 3.1, w: 3.3, h: 0.9, fontSize: 13, color: "FFD3DB", objectName: nm(2 + i) });
    text(s, "After: " + a, { x: x + 0.3, y: 4.05, w: 3.3, h: 0.95, fontSize: 13, color: "CFFAF1", objectName: nm(2 + i) });
  });
  text(s, "Next steps for production", { x: 0.6, y: 5.35, w: 6, h: 0.35, fontSize: 16, bold: true, color: HEX.amber, objectName: nm(5) });
  const next = ["CA certificates (PKI)", "RFC 3161 timestamps", "HSM for keys", "PAdES embedded signatures"];
  next.forEach((t, i) => {
    s.addShape("roundRect", { x: 0.6 + i * 3.06, y: 5.95, w: 2.88, h: 0.55, rectRadius: 0.27, fill: { color: HEX.card2 }, line: { color: HEX.line }, objectName: nm(6 + i, "zoom") });
    text(s, t, { x: 0.6 + i * 3.06, y: 5.95, w: 2.88, h: 0.55, fontSize: 13, align: "center", valign: "middle", objectName: nm(6 + i, "zoom") });
  });
  s.addNotes(notesFor("Speaker 3 – Tú (~0:40). Three fixed bugs with tests; honest limitations and next steps."));

  // ============================================================ 11. CONCLUSION
  s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "3 · Non-repudiation & wrap-up (Tú)" });
  s.addImage({ data: BADGE.data, x: 11.05, y: 0.45, w: 1.65, h: 1.65 / BADGE.ratio, altText: "Ton Duc Thang University logo", objectName: nm(1, "fade") });
  text(s, "CONCLUSION", { x: 0.7, y: 0.8, w: 6, h: 0.3, fontSize: 12, bold: true, charSpacing: 3, color: HEX.teal, objectName: nm(1, "fade") });
  text(s, "Implementation details decide security", { x: 0.7, y: 1.3, w: 8.5, h: 1.6, fontSize: 44, bold: true, fontFace: THEME.headFontFace, objectName: nm(2) });
  const take = [["shield", "Integrity & authentication", "re-verified signatures + proof-of-possession"], ["scale", "Non-repudiation", "signed receipts in a tamper-evident hash chain"], ["lock", "Key safety", "private keys never leave the user's browser"]];
  take.forEach(([ic, t, d], i) => {
    const y = 3.25 + i * 0.95;
    icon(s, ic, 0.7, y, 0.65, 3 + i);
    text(s, t, { x: 1.55, y: y - 0.02, w: 6.5, h: 0.38, fontSize: 18, bold: true, objectName: nm(3 + i) });
    text(s, d, { x: 1.55, y: y + 0.36, w: 6.5, h: 0.32, fontSize: 14, color: "CFE0F5", objectName: nm(3 + i) });
  });
  card(s, 9.1, 2.1, 3.55, 3.6, 6, HEX.card);
  icon(s, "question", 10.15, 2.45, 1.45, 6);
  text(s, "Questions?", { x: 9.1, y: 4.1, w: 3.55, h: 0.6, fontSize: 28, bold: true, align: "center", fontFace: THEME.headFontFace, objectName: nm(6) });
  text(s, "Thank you", { x: 9.1, y: 4.75, w: 3.55, h: 0.4, fontSize: 16, align: "center", color: HEX.teal, objectName: nm(6) });
  icon(s, "github", 0.7, 6.25, 0.5, 7, "fade");
  text(s, "github.com/duongtranquockhanhwork/final-BMTT", { x: 1.35, y: 6.33, w: 7, h: 0.35, fontSize: 14, color: HEX.muted, fontFace: "Courier New", objectName: nm(7, "fade") });
  s.addNotes(notesFor("Speaker 3 – Tú (~0:30). Conclusion, repository link, invite questions."));

  await pres.writeFile({ fileName: OUT });
  const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
}
main().catch(e => { console.error(e); process.exit(1); });
