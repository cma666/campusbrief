// Builds CampusBrief_GE2340_Group13.pptx. Run: NODE_PATH=<codex node_modules> node build-deck.js
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const lucide = require("lucide");
// apply_theme.js writes the theme colours into the .pptx; without it PowerPoint falls back to Office colours.
const applyTheme = process.env.PPTX_SKILL ? require(process.env.PPTX_SKILL + "/scripts/apply_theme.js").applyTheme : null;

const here = __dirname;
const OUT = path.join(here, "CampusBrief_GE2340_Group13.pptx");
const team = JSON.parse(fs.readFileSync(path.join(here, "team.json"), "utf8"));
const resultsFile = path.join(here, "..", "eval", "results.json");
const R = fs.existsSync(resultsFile) ? JSON.parse(fs.readFileSync(resultsFile, "utf8")).summary : null;

const THEME = {
  name: "CampusBrief",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1A1D2E", lt1: "FFFFFF", dk2: "4A4F66", lt2: "F2F3F7",
    accent1: "C2185B", // activity magenta (same as the planner marker)
    accent2: "1E6FD9", // assignments blue
    accent3: "7A8094", // notifications gray
    accent4: "E39B2D", // personal amber
    accent5: "2E9E6A", // verified green
    accent6: "D64545", // rejected red
    hlink: "1E6FD9", folHlink: "6D3FB5",
  },
};
const H = THEME.colors;
const CAT = {
  activity: { label: "Activities", color: H.accent1, icon: "CalendarCheck" },
  assignments: { label: "Assignments", color: H.accent2, icon: "NotebookPen" },
  notification: { label: "Notifications", color: H.accent3, icon: "Bell" },
  personal: { label: "Personal", color: H.accent4, icon: "User" },
};

// ---------- icons ----------
const iconCache = {};
async function icon(name, color, px = 256) {
  const k = name + color;
  if (iconCache[k]) return iconCache[k];
  const node = lucide[name];
  if (!node) throw Error("No lucide icon " + name);
  const inner = node.map(([tag, attrs]) => "<" + tag + " " + Object.entries(attrs).map(([a, v]) => a + '="' + v + '"').join(" ") + "/>").join("");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${px}" height="${px}" viewBox="0 0 24 24" fill="none" stroke="#${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return (iconCache[k] = "image/png;base64," + buf.toString("base64"));
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9"; // 10 x 5.625
  pres.title = "CampusBrief - GE2340 Group 13";
  pres.author = "GE2340 Group 13";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------- layouts ----------
  pres.defineSlideMaster({
    title: "DARK",
    background: { color: H.dk1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.35, w: 8.8, h: 1.1, fontSize: 44, bold: true, color: C.background1, fontFace: "Arial", valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 2.55, w: 8.8, h: 0.9, fontSize: 18, color: "C9CCDA", valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENT",
    background: { color: H.lt1 },
    margin: [0.5, 0.5, 0.5, 0.5],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.75, fontSize: 28, bold: true, color: C.text1, fontFace: "Arial", valign: "middle", align: "left", margin: 0 }, text: "" } },
      { text: { text: "CampusBrief  ·  GE2340 Group 13", options: { x: 0.5, y: 5.22, w: 5, h: 0.25, fontSize: 9, color: H.accent3, margin: 0 } } },
    ],
    slideNumber: { x: 9.0, y: 5.22, w: 0.5, h: 0.25, fontSize: 9, color: H.accent3, align: "right" },
  });

  const note = (s, speaker, text) => s.addNotes("[" + speaker + "] " + text);
  const speaker = (i) => team.members[i] || "Member " + (i + 1);
  let n = 0;
  const box = (s, x, y, w, h, fill, extra = {}) =>
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: "card" + ++n, ...extra });
  const txt = (s, text, o) => s.addText(text, { isTextBox: true, margin: 0, fontSize: 14, color: C.text1, valign: "top", ...o });
  async function badge(s, name, color, x, y, d = 0.5) {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color }, line: { color }, objectName: "badge" + ++n });
    s.addImage({ data: await icon(name, "FFFFFF"), x: x + d * 0.22, y: y + d * 0.22, w: d * 0.56, h: d * 0.56 });
  }
  const pct = (v) => (v == null ? "—" : Math.round(v * 100) + "%");

  // ================= 1. Title =================
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "DARK", sectionTitle: "Introduction" });
  s.addText("CampusBrief", { placeholder: "title" });
  s.addText("Turning a flooded school inbox into a verified, actionable brief", { placeholder: "body" });
  txt(s, "GE2340 Artificial Intelligence: Past, Present, and Future  ·  Group 13  ·  Semester A 2026/27", { x: 0.6, y: 3.45, w: 8.8, h: 0.3, fontSize: 12, color: "9EA3B8" });
  txt(s, team.members.map((m) => ({ text: m, options: { breakLine: false } })).reduce((a, r, i) => (i ? a.concat([{ text: "   ·   ", options: { color: "5D6380" } }, r]) : [r]), []), { x: 0.6, y: 4.2, w: 8.8, h: 0.4, fontSize: 15, bold: true, color: C.background1 });
  // four lane chips as a visual signature
  Object.values(CAT).forEach((c, i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6 + i * 1.55, y: 0.6, w: 1.4, h: 0.36, rectRadius: 0.18, fill: { color: c.color }, line: { color: c.color }, objectName: "chip" + i });
    txt(s, c.label, { x: 0.6 + i * 1.55, y: 0.6, w: 1.4, h: 0.36, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle" });
  });
  note(s, speaker(0), "Hello, we are Group 13. Our project is CampusBrief, an Outlook add-in that uses a large language model to read the school emails a student selects and turn them into a short brief, sorted into four lanes, with verified dates that can go into a planner. I will introduce the problem, then each of us presents one part: the AI design, the safety checks, and our evaluation.");

  // ================= 2. Problem =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
  s.addText("100 school emails in 9 days", { placeholder: "title" });
  txt(s, "One member's CityUHK inbox, 2–11 November 2026", { x: 0.5, y: 1.02, w: 9, h: 0.3, fontSize: 14, color: C.text2 });
  const stats = [
    ["≈11", "new emails every day", "Mail", H.dk1],
    ["43", "ask you to sign up before a cutoff", "CalendarClock", H.accent1],
    ["45", "are repeats of a subject already received", "Copy", H.accent3],
  ];
  for (const [i, [big, label, ic, col]] of stats.entries()) {
    const x = 0.5 + i * 3.05;
    box(s, x, 1.55, 2.85, 2.35, H.lt2);
    await badge(s, ic, col, x + 0.3, 1.8, 0.55);
    txt(s, big, { x: x + 0.3, y: 2.45, w: 2.4, h: 0.85, fontSize: 48, bold: true, color: col, fontFace: "Arial" });
    txt(s, label, { x: x + 0.3, y: 3.3, w: 2.35, h: 0.5, fontSize: 14, color: C.text2 });
  }
  txt(s, [
    { text: "The real cost: ", options: { bold: true } },
    { text: "deadlines and signup windows are buried inside CAP digests, Canvas notices and hall newsletters, so students miss them or spend time re-reading." },
  ], { x: 0.5, y: 4.15, w: 9, h: 0.7, fontSize: 14 });
  note(s, speaker(0), "We collected the last 100 emails from one member's school inbox. That is about eleven a day. Forty-three of them ask the student to register for something before a cutoff, and forty-five repeat a subject that already arrived, mostly Canvas sending the same notice twice. The important actions are buried inside long digests, so they are easy to miss.");

  // ================= 3. Inbox composition =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
  s.addText("What a student inbox actually contains", { placeholder: "title" });
  const dist = [["Activities", 49], ["Notifications", 36], ["Assignments", 14], ["Personal", 1]];
  s.addChart(pres.charts.BAR, [{ name: "Emails", labels: dist.map((d) => d[0]), values: dist.map((d) => d[1]) }], {
    x: 0.4, y: 1.15, w: 5.2, h: 3.8, barDir: "bar", objectName: "category chart",
    chartColors: [H.accent1, H.accent3, H.accent2, H.accent4], varyColors: true,
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: H.dk2, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", catAxisOrientation: "maxMin",
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    showTitle: true, title: "Human label for each of the 100 emails", titleFontSize: 12, titleColor: H.dk2, titleFontFace: "+mn-lt",
  });
  const obs = [
    ["Half are activities", "43 of the 49 need a registration before a cutoff that is not the event date."],
    ["Few real assignments", "Only 14 ask for a submission, quiz or exam. Grade releases look similar but need no action."],
    ["Digests mix everything", "One CAP digest can hold eight unrelated dates, so no single date can be trusted blindly."],
  ];
  obs.forEach(([h, b], i) => {
    const y = 1.25 + i * 1.25;
    box(s, 5.9, y, 3.6, 1.1, H.lt2);
    txt(s, h, { x: 6.1, y: y + 0.12, w: 3.25, h: 0.3, fontSize: 15, bold: true });
    txt(s, b, { x: 6.1, y: y + 0.44, w: 3.25, h: 0.6, fontSize: 12, color: C.text2 });
  });
  note(s, speaker(0), "We labelled every email by hand. Almost half are activities, and most of those need a registration before a cutoff that is different from the event date. Only fourteen are real assignments. Grade releases look like assignments but need no action. CAP digests mix many announcements with many dates. These observations shaped our design.");

  // ================= 4. Solution flow =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Introduction" });
  s.addText("CampusBrief in one picture", { placeholder: "title" });
  const steps = [
    ["MousePointerClick", "Select", "Pick 1–10 emails in Outlook on the web and open the add-in"],
    ["BrainCircuit", "Summarise", "DeepSeek writes one card per email and an overview"],
    ["ShieldCheck", "Verify", "Local code checks every card against the original email"],
    ["CalendarCheck", "Plan", "Add verified events and deadlines to the built-in planner"],
  ];
  for (const [i, [ic, h, b]] of steps.entries()) {
    const x = 0.5 + i * 2.32;
    box(s, x, 1.35, 2.07, 2.45, H.lt2);
    await badge(s, ic, i === 2 ? H.accent5 : H.dk1, x + 0.25, 1.6, 0.6);
    txt(s, String(i + 1) + "  " + h, { x: x + 0.25, y: 2.35, w: 1.7, h: 0.35, fontSize: 17, bold: true, fontFace: "Arial" });
    txt(s, b, { x: x + 0.25, y: 2.75, w: 1.65, h: 0.95, fontSize: 12, color: C.text2 });
    if (i < 3) s.addImage({ data: await icon("ChevronRight", H.accent3), x: x + 2.07, y: 2.42, w: 0.25, h: 0.25 });
  }
  Object.values(CAT).forEach((c, i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5 + i * 2.32, y: 4.15, w: 2.07, h: 0.42, rectRadius: 0.21, fill: { color: c.color }, line: { color: c.color }, objectName: "lane" + i });
    txt(s, c.label, { x: 0.5 + i * 2.32, y: 4.15, w: 2.07, h: 0.42, fontSize: 13, bold: true, color: C.background1, align: "center", valign: "middle" });
  });
  txt(s, "Every email lands in exactly one lane", { x: 0.5, y: 4.65, w: 9, h: 0.3, fontSize: 11, color: C.text2, italic: true });
  note(s, speaker(0), "Here is the whole workflow. The student selects up to ten emails and opens CampusBrief. The model writes one card per email. Then, and this is the key part, our own code checks every card against the original email. Only what passes appears in the brief, sorted into four lanes, and verified dates can be added to the planner. Now my teammate will explain the AI design.");

  // ================= 5. AI task formulation =================
  pres.addSection({ title: "AI design" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "AI design" });
  s.addText("Framing it as an AI task", { placeholder: "title" });
  box(s, 0.5, 1.2, 4.1, 2.9, H.lt2);
  await badge(s, "Inbox", H.dk1, 0.75, 1.42, 0.5);
  txt(s, "Input (per email)", { x: 1.4, y: 1.48, w: 3, h: 0.4, fontSize: 17, bold: true });
  txt(s, [
    { text: "Subject", options: { bullet: true, breakLine: true } },
    { text: "Received time (HKT)", options: { bullet: true, breakLine: true } },
    { text: "Body text, first 3,000 characters", options: { bullet: true, breakLine: true } },
    { text: "No attachments, no sender address", options: { bullet: true } },
  ], { x: 0.8, y: 2.1, w: 3.6, h: 1.8, fontSize: 14, paraSpaceAfter: 6 });
  s.addImage({ data: await icon("ArrowRight", H.accent3), x: 4.7, y: 2.45, w: 0.4, h: 0.4 });
  box(s, 5.2, 1.2, 4.3, 2.9, H.dk1);
  await badge(s, "Braces", H.accent1, 5.45, 1.42, 0.5);
  txt(s, "Output (JSON card)", { x: 6.1, y: 1.48, w: 3.2, h: 0.4, fontSize: 17, bold: true, color: C.background1 });
  txt(s, [
    { text: "category", options: { bold: true, color: "FFFFFF" } }, { text: " one of 4 lanes", options: { color: "C9CCDA", breakLine: true } },
    { text: "title, summary", options: { bold: true, color: "FFFFFF" } }, { text: " one short sentence", options: { color: "C9CCDA", breakLine: true } },
    { text: "registration", options: { bold: true, color: "FFFFFF" } }, { text: " explicit signup? yes/no", options: { color: "C9CCDA", breakLine: true } },
    { text: "dateQuote", options: { bold: true, color: "FFFFFF" } }, { text: " exact text of the event date", options: { color: "C9CCDA", breakLine: true } },
    { text: "evidenceQuote", options: { bold: true, color: "FFFFFF" } }, { text: " passage supporting the action", options: { color: "C9CCDA" } },
  ], { x: 5.5, y: 2.1, w: 3.85, h: 1.9, fontSize: 13, paraSpaceAfter: 4 });
  txt(s, [
    { text: "Task type: ", options: { bold: true } },
    { text: "zero-shot text classification + information extraction + abstractive summarisation, solved by one prompted LLM call (temperature 0, JSON mode)." },
  ], { x: 0.5, y: 4.3, w: 9, h: 0.6, fontSize: 14 });
  note(s, speaker(1), "We framed the problem as three NLP tasks at once: classify each email into one of four lanes, extract the action, signup flag and event date, and write a one-sentence summary. The input is only the subject, the time and the first three thousand characters of the body. The output is a strict JSON card. Importantly, the model must quote the date exactly as written, not rewrite it. That makes it checkable.");

  // ================= 6. Approach comparison =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "AI design" });
  s.addText("Why a prompted LLM, plus our own checks", { placeholder: "title" });
  const head = (t, hi) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: hi ? H.accent1 : H.dk2 }, align: "center", valign: "middle" } });
  const cell = (t, hi) => ({ text: t, options: { color: H.dk1, fill: { color: hi ? "FBE7EF" : "FFFFFF" }, valign: "middle" } });
  const rowsCmp = [
    ["", "Keyword rules", "Fine-tuned classifier", "LLM + validation (ours)"],
    ["Labelled data needed", "None", "Thousands of emails", "None (zero-shot)"],
    ["New email formats", "Breaks easily", "Needs retraining", "Handles by reading"],
    ["Summaries & date extraction", "No", "Separate models", "One call"],
    ["Risk of made-up output", "None", "Low", "Real, so we verify it"],
    ["Cost per run", "Free", "Training compute", "Pay per call, user's key"],
  ];
  s.addTable(rowsCmp.map((r, i) => r.map((c, j) => (i === 0 ? (j === 0 ? cell("") : head(c, j === 3)) : j === 0 ? { text: c, options: { bold: true, color: H.dk1, fill: { color: H.lt2 }, valign: "middle" } } : cell(c, j === 3)))), {
    x: 0.5, y: 1.2, w: 9, colW: [2.4, 2.0, 2.2, 2.4], rowH: 0.52, fontSize: 13, fontFace: "Calibri", border: { type: "solid", pt: 1, color: "E1E3EA" }, objectName: "comparison table",
  });
  txt(s, "An LLM gives flexibility without training data. We accept its risk of hallucination only because every card is verified afterwards.", { x: 0.5, y: 4.45, w: 9, h: 0.5, fontSize: 13, color: C.text2, italic: true });
  note(s, speaker(1), "In our proposal we compared three approaches. Keyword rules are cheap but break on every new format. A fine-tuned classifier like BERT would need thousands of labelled emails and still could not summarise or extract dates. A prompted large language model needs no training data and does all three tasks in one call. Its weakness is that it can make things up, which we learned about in the lectures on LLMs. So our design is: let the model propose, and let code verify. Each run is billed to the student's own DeepSeek key.");

  // ================= 7. Architecture =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "AI design" });
  s.addText("Architecture: your laptop stays in control", { placeholder: "title" });
  const nodes = [
    ["Outlook on the web", "Task pane reads only the emails you selected", "Mail", H.accent2],
    ["Local service", "Node.js on https://localhost:3444, key kept in memory", "Server", H.dk1],
    ["DeepSeek API", "Returns JSON cards; never sees attachments", "BrainCircuit", H.accent1],
  ];
  for (const [i, [h, b, ic, col]] of nodes.entries()) {
    const x = 0.5 + i * 3.15;
    box(s, x, 1.3, 2.75, 1.75, H.lt2);
    await badge(s, ic, col, x + 0.25, 1.5, 0.55);
    txt(s, h, { x: x + 0.25, y: 2.15, w: 2.3, h: 0.35, fontSize: 16, bold: true });
    txt(s, b, { x: x + 0.25, y: 2.5, w: 2.35, h: 0.5, fontSize: 12, color: C.text2 });
    if (i < 2) s.addImage({ data: await icon("ArrowLeftRight", H.accent3), x: x + 2.82, y: 2.0, w: 0.3, h: 0.3 });
  }
  const privacy = [
    ["Lock", "API key typed at a hidden prompt, never saved to disk"],
    ["FileText", "Max 10 emails × 3,000 characters per request"],
    ["HardDrive", "Planner entries stay in this browser, per mailbox"],
    ["ShieldAlert", "Only localhost origin accepted; 25 s timeout; 3 runs at once"],
  ];
  for (const [i, [ic, t]] of privacy.entries()) {
    const x = 0.5 + (i % 2) * 4.6, y = 3.35 + Math.floor(i / 2) * 0.72;
    s.addImage({ data: await icon(ic, H.accent5), x, y: y + 0.05, w: 0.32, h: 0.32 });
    txt(s, t, { x: x + 0.45, y, w: 4.0, h: 0.45, fontSize: 13, valign: "middle" });
  }
  note(s, speaker(1), "This is the architecture. The add-in runs inside Outlook on the web and reads only the emails the student selected. It sends them to a small Node.js service on the student's own computer, which holds the DeepSeek key in memory only. That service calls DeepSeek and validates the answer before anything is shown. Planner entries never leave the browser. We chose this design because of the privacy issues from our lecture on AI security and ethics: there is no shared server holding other students' email.");

  // ================= 8. Verification =================
  pres.addSection({ title: "Verification" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Verification" });
  s.addText("The model proposes, our code verifies", { placeholder: "title" });
  const checks = [
    ["ListChecks", "Coverage", "Exactly one card per email; no duplicates, no missing or invented sources"],
    ["Quote", "Date must be quoted", "dateQuote has to appear word-for-word in the email before it is parsed"],
    ["CalendarX", "Cutoff ≠ event", "Dates next to “apply by”, “deadline”, “cancelled” or “pending” are rejected"],
    ["UserX", "No invented people", "Multi-word names in a card must appear in that same email"],
    ["GraduationCap", "Grade releases", "“Assignment graded” notices are forced to Notifications, not Assignments"],
    ["ShieldBan", "Prompt injection", "Email text is treated as data; instructions inside it are ignored"],
  ];
  for (const [i, [ic, h, b]] of checks.entries()) {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.5 + col * 4.6, y = 1.2 + row * 1.25;
    box(s, x, y, 4.4, 1.08, H.lt2);
    await badge(s, ic, H.accent5, x + 0.2, y + 0.24, 0.6);
    txt(s, h, { x: x + 1.0, y: y + 0.14, w: 3.25, h: 0.32, fontSize: 15, bold: true });
    txt(s, b, { x: x + 1.0, y: y + 0.47, w: 3.25, h: 0.55, fontSize: 12, color: C.text2 });
  }
  note(s, speaker(2), "This slide is the heart of our project. A language model can hallucinate, so we never trust its output directly. Six checks run on every brief. Every email must get exactly one card. A date only reaches the planner if the model quoted it word for word from the email. Dates next to words like apply by, deadline or cancelled are rejected as event dates. A person's full name must appear in that same email. Grade releases are moved to Notifications. And the prompt tells the model to treat email text as data, which defends against prompt injection. If a check fails, the student sees an error and can retry; we never show an unverified answer.");

  // ================= 9. Worked example =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Verification" });
  s.addText("Example: a signup cutoff is not the event", { placeholder: "title" });
  box(s, 0.5, 1.2, 4.3, 3.0, H.lt2);
  txt(s, "Original email (real, sanitized)", { x: 0.75, y: 1.35, w: 3.9, h: 0.3, fontSize: 11, color: C.text2, bold: true });
  txt(s, "[Extended Application] 2-Day Learning Trip to Greater Bay Area", { x: 0.75, y: 1.7, w: 3.85, h: 0.55, fontSize: 14, bold: true });
  txt(s, [
    { text: "“…submit your application via CRESDA by ", options: {} },
    { text: "13 November 2026", options: { bold: true, color: H.accent6 } },
    { text: " (Friday)…”", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "“Date: ", options: {} },
    { text: "21-22 December 2026", options: { bold: true, color: H.accent5 } },
    { text: "”", options: {} },
  ], { x: 0.75, y: 2.4, w: 3.85, h: 1.5, fontSize: 14, color: C.text2 });
  s.addImage({ data: await icon("ArrowRight", H.accent3), x: 4.95, y: 2.85, w: 0.4, h: 0.4 });
  box(s, 5.5, 1.2, 4.0, 1.7, "FBE7EF");
  txt(s, "ACTIVITY", { x: 5.75, y: 1.35, w: 2, h: 0.28, fontSize: 11, bold: true, color: H.accent1 });
  txt(s, "Apply for GBA learning trip", { x: 5.75, y: 1.65, w: 3.6, h: 0.35, fontSize: 16, bold: true });
  txt(s, "Apply via CRESDA by 13 Nov for the 21–22 Dec trip.", { x: 5.75, y: 2.05, w: 3.6, h: 0.6, fontSize: 13, color: C.text2 });
  const marks = [
    ["13 Nov", "Cannot become the event date: it follows “by”", H.accent6, "CircleX"],
    ["21–22 Dec", "Accepted: exact quote, event context", H.accent5, "CircleCheck"],
  ];
  for (const [i, [d, t, col, ic]] of marks.entries()) {
    const y = 3.15 + i * 0.85;
    s.addImage({ data: await icon(ic, col), x: 5.55, y: y + 0.08, w: 0.4, h: 0.4 });
    txt(s, d, { x: 6.1, y, w: 1.3, h: 0.55, fontSize: 18, bold: true, color: col, valign: "middle" });
    txt(s, t, { x: 7.45, y, w: 2.05, h: 0.55, fontSize: 12, color: C.text2, valign: "middle" });
  }
  note(s, speaker(2), "Here is a real example from our inbox. The email has two dates: the application cutoff on 13 November and the trip itself on 21 to 22 December. A careless summary would put 13 November in the calendar as the event. Our validator checks the words around the quoted date; because 13 November follows the word by, it can never become the event date. In our test run the model chose the trip date, not the cutoff. Our first version put it on 22 rather than 21 December; we found and fixed that bug during evaluation, as we will show later. The trip date is accepted, shown as a dashed tentative marker, and becomes solid only after the student confirms they registered.");

  // ================= 10. Evaluation setup =================
  pres.addSection({ title: "Evaluation" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evaluation" });
  s.addText("How we evaluated it", { placeholder: "title" });
  const evalSteps = [
    ["Inbox", "Collect", "100 most recent real school emails, names and links removed"],
    ["Tags", "Label", "For each: correct lane, main action, signup Yes / No / Unclear, event or due date"],
    ["Play", "Run", "Exact production prompt and validator, 10 emails per call, like the add-in"],
    ["ChartColumn", "Score", "Lane accuracy and F1, signup accuracy, date correct / wrong / abstained"],
  ];
  for (const [i, [ic, h, b]] of evalSteps.entries()) {
    const y = 1.2 + i * 0.88;
    await badge(s, ic, H.dk1, 0.5, y + 0.08, 0.55);
    txt(s, h, { x: 1.25, y: y + 0.08, w: 1.4, h: 0.55, fontSize: 17, bold: true, valign: "middle" });
    txt(s, b, { x: 2.65, y: y + 0.08, w: 4.0, h: 0.55, fontSize: 13, color: C.text2, valign: "middle" });
  }
  box(s, 6.95, 1.2, 2.55, 2.95, H.lt2);
  txt(s, "Honest caveat", { x: 7.15, y: 1.38, w: 2.2, h: 0.3, fontSize: 14, bold: true, color: H.accent6 });
  txt(s, "Labels were first drafted with AI help, then every row was reviewed and corrected by us. The set is small (100) and comes from one student's inbox, so results show feasibility, not a general benchmark.", { x: 7.15, y: 1.75, w: 2.2, h: 2.75, fontSize: 12, color: C.text2 });
  note(s, speaker(2), "To measure quality, we built a labelled test set from the hundred real emails. For every email we recorded the correct lane, the main action, whether a signup is needed, and the event or due date. We then ran the exact same prompt and validator that the add-in uses, ten emails per call. One caveat: our labels were drafted with AI help and then reviewed by us, and the set is small and from one inbox, so these numbers show feasibility rather than a benchmark.");

  // ================= 11. Results headline =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evaluation" });
  s.addText("Results on 100 real emails", { placeholder: "title" });
  const dPrec = R && R.dates.correct + R.dates.wrong ? R.dates.correct / (R.dates.correct + R.dates.wrong) : null;
  const heads = [
    [pct(R?.categoryAccuracy), "lane accuracy", R ? `${Math.round(R.categoryAccuracy * R.scored)} of ${R.scored} emails` : "pending run", H.dk1],
    [pct(R && R.signup.n ? R.signup.correct / R.signup.n : null), "signup flag correct", R ? `${R.signup.n} activities with a clear label` : "pending run", H.accent1],
    [R ? `${pct(R.datesStrict.correct / R.datesStrict.n)}→${pct(R.datesAfterFix.correct / R.datesAfterFix.n)}` : pct(null), "dates on the exact day", R ? `${R.datesStrict.correct}/${R.datesStrict.n} as tested; ${R.datesAfterFix.correct}/${R.datesAfterFix.n} after our range fix` : "pending run", H.accent5],
  ];
  heads.forEach(([big, label, sub, col], i) => {
    const x = 0.5 + i * 3.05;
    box(s, x, 1.2, 2.85, 1.85, H.lt2);
    txt(s, big, { x: x + 0.25, y: 1.3, w: 2.45, h: 0.85, valign: "middle", fit: "none", fontSize: big.length > 5 ? 27 : 44, bold: true, color: col, fontFace: "Arial" });
    txt(s, label, { x: x + 0.25, y: 2.15, w: 2.4, h: 0.35, fontSize: 14, bold: true });
    txt(s, sub, { x: x + 0.25, y: 2.5, w: 2.45, h: 0.45, fontSize: 12, color: C.text2 });
  });
  if (R) {
    const pc = R.perClass.filter((p) => p.support > 1);
    s.addChart(pres.charts.BAR, [
      { name: "Precision", labels: pc.map((p) => CAT[p.category].label), values: pc.map((p) => Math.round(p.precision * 100)) },
      { name: "Recall", labels: pc.map((p) => CAT[p.category].label), values: pc.map((p) => Math.round(p.recall * 100)) },
    ], {
      x: 0.5, y: 3.2, w: 9, h: 1.85, barDir: "col", barGapWidthPct: 60, objectName: "per-lane chart",
      chartColors: [H.dk1, H.accent3], showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 10, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: '0"%"',
      catAxisLabelColor: H.dk2, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMaxVal: 115, valAxisMinVal: 0,
      valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: true, legendPos: "r", legendFontSize: 11, legendFontFace: "+mn-lt", legendColor: H.dk2,
    });
  } else {
    txt(s, "Per-lane precision / recall chart appears here after the evaluation run.", { x: 0.5, y: 3.5, w: 9, h: 0.5, fontSize: 14, color: C.text2, italic: true });
  }
  note(s, speaker(3), R
    ? `Here are our results on all one hundred emails. The lane was correct for ${pct(R.categoryAccuracy)} of them. Notifications and activities are very reliable; assignments are the hard case, which I will explain on the next slide. The signup flag was right for ${R.signup.correct} of ${R.signup.n} activities, and it never claimed a signup that did not exist. For the ${R.datesStrict.n} emails with one clear event or due date, ${R.datesStrict.correct} landed on exactly the right day as tested. All ${R.datesStrict.wrong} misses were multi-day events, like 21 to 22 December, placed on their last day instead of the first. We fixed the parser, replayed the same model answers through it, and got ${R.datesAfterFix.correct} out of ${R.datesAfterFix.n}. The whole run used about ${Math.round((R.usage.prompt + R.usage.completion) / 1000)} thousand tokens, and each batch of ten emails took about ${(R.latencyMs.median / 1000).toFixed(1)} seconds.`
    : "Results will be filled in after the evaluation run.");

  // ================= 12. Error analysis =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Evaluation" });
  s.addText("Where it still goes wrong", { placeholder: "title" });
  if (R) {
    const a = R.confusion.assignments;
    s.addChart(pres.charts.BAR, [{ name: "Emails", labels: ["Assignments", "Notifications", "Activities"], values: [a.assignments, a.notification, a.activity] }], {
      x: 0.5, y: 1.15, w: 4.3, h: 2.2, barDir: "bar", objectName: "assignment lane chart", catAxisOrientation: "maxMin",
      chartColors: [H.accent2, H.accent3, H.accent1], varyColors: true, showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
      catAxisLabelColor: H.dk2, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: `Where the ${R.perClass.find((p) => p.category === "assignments").support} real assignment emails went`, titleFontSize: 12, titleColor: H.dk2, titleFontFace: "+mn-lt",
    });
    box(s, 0.5, 3.55, 4.3, 1.35, H.lt2);
    txt(s, [
      { text: `${R.guardrailChanged} cards relabelled, ${R.validatorRejections.length} batches rejected`, options: { fontSize: 15, bold: true, color: H.dk1, breakLine: true } },
      { text: "On this set the checks never had to fire. They are a safety net; the accuracy came from the prompt.", options: { fontSize: 12, color: H.dk2 } },
    ], { x: 0.75, y: 3.7, w: 3.9, h: 1.1 });
  }
  const errs = team.errorNotes || [];
  txt(s, "What we learned from the mistakes", { x: 5.1, y: 1.2, w: 4.4, h: 0.35, fontSize: 16, bold: true });
  txt(s, errs.length ? errs.map((e, i) => ({ text: e, options: { bullet: true, breakLine: i < errs.length - 1 } })) : [{ text: "Error notes appear here after the evaluation run.", options: { italic: true } }],
    { x: 5.1, y: 1.65, w: 4.4, h: 3.3, fontSize: 13, color: C.text2, paraSpaceAfter: 8 });
  note(s, speaker(3), "The weakest lane is Assignments. Of the fourteen real assignment emails, only six were caught; six were treated as plain notices and two as activities. Most of these are quiz seat-plan changes and Canvas digests: they look like announcements, but they mean a quiz is coming. The eleven wrong lanes come from only five distinct subjects, because Canvas sends duplicates. Signup was missed three times, but the system never invented a registration. We also found a real bug: our date parser read 21-22 December as only 22 December, so seven multi-day events landed on their last day. Our first scoring script missed it, because it parsed the labels with the same parser. We fixed the parser, added regression tests, and all seven now land on the first day. Checking the scorer itself was a lesson for us. Finally, an honest finding: on this test set our validator never had to change or reject anything, so the accuracy came from the prompt, and the checks are a safety net for the cases we did not see here.");

  // ================= 13. Pros and cons =================
  pres.addSection({ title: "Discussion" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Discussion" });
  s.addText("Using AI here: pros and cons", { placeholder: "title" });
  const pros = ["No training data: works on day one with a new inbox", "One call classifies, extracts and summarises", "Verification turns a hallucination into a visible, safe failure", "Private by design: no shared server, user's own key"];
  const cons = ["Needs a paid API key and an always-on local service", "Email text leaves the device to a third-party model", "Outlook requires the broad ReadWriteMailbox permission", "Rules for dates are hand-written and English-only"];
  for (const [i, [h, list, col, ic]] of [["Pros", pros, H.accent5, "ThumbsUp"], ["Cons", cons, H.accent6, "ThumbsDown"]].entries()) {
    const x = 0.5 + i * 4.6;
    box(s, x, 1.2, 4.4, 3.75, H.lt2);
    await badge(s, ic, col, x + 0.25, 1.4, 0.5);
    txt(s, h, { x: x + 0.9, y: 1.43, w: 3, h: 0.45, fontSize: 18, bold: true, valign: "middle" });
    txt(s, list.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < list.length - 1 } })), { x: x + 0.3, y: 2.1, w: 3.9, h: 2.7, fontSize: 14, paraSpaceAfter: 10 });
  }
  note(s, speaker(3), "Is AI the right tool here? On the plus side, it needs no training data, handles any email format, and our verification layer turns hallucinations into visible errors instead of silent mistakes. On the minus side, students need a paid API key and must keep a local service running; email text is sent to a third-party model; Outlook asks for a broader permission than we actually use; and our date rules are hand-written for English.");

  // ================= 14. Limitations & future =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Discussion" });
  s.addText("Limitations and next steps", { placeholder: "title" });
  const lim = [
    ["Laptop", "Tested on Mac + Chrome only", "Verify Windows and the new Outlook desktop app"],
    ["MousePointerClick", "Manual selection of ≤10 emails", "Auto-brief the newest emails each morning"],
    ["Database", "100 emails from one inbox", "Larger, multi-student test set with two independent labellers"],
    ["Cpu", "Cloud model sees email text", "Try a small local model to keep text on the device"],
  ];
  for (const [i, [ic, a, b]] of lim.entries()) {
    const y = 1.2 + i * 0.93;
    await badge(s, ic, H.dk2, 0.5, y + 0.1, 0.55);
    txt(s, a, { x: 1.25, y: y + 0.1, w: 3.6, h: 0.55, fontSize: 15, bold: true, valign: "middle" });
    s.addImage({ data: await icon("ArrowRight", H.accent3), x: 4.9, y: y + 0.24, w: 0.28, h: 0.28 });
    txt(s, b, { x: 5.4, y: y + 0.1, w: 4.1, h: 0.55, fontSize: 14, color: C.text2, valign: "middle" });
  }
  note(s, speaker(3), "Our main limitations and what we would do next: we only verified the setup on Mac with Chrome; the student has to select emails by hand; our test set is small and from one inbox; and a cloud model sees the email text. Next steps would be a morning auto-brief, a bigger test set labelled by two people independently, and trying a small local model so text never leaves the laptop.");

  // ================= 15. Close =================
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "Discussion" });
  txt(s, "Let the model read.\nLet code check.", { x: 0.6, y: 0.9, w: 8.8, h: 1.5, fontSize: 38, bold: true, fontFace: "Arial", color: C.background1, valign: "bottom" });
  s.addText("CampusBrief turns a busy inbox into four lanes and a planner you can trust, because no date reaches your calendar without a quote from the original email.", { placeholder: "body" });
  txt(s, "Thank you  ·  Questions?", { x: 0.6, y: 4.2, w: 8.8, h: 0.5, fontSize: 20, bold: true, color: C.background1 });
  note(s, speaker(0), "To conclude: large language models are good at reading messy email, but they should not be trusted blindly. CampusBrief lets the model read and lets code check, so every date in the planner comes with a quote from the original email. Thank you for watching.");

  await pres.writeFile({ fileName: OUT });
  if (applyTheme) await applyTheme(OUT, THEME);
  else console.warn("PPTX_SKILL not set: theme colours not applied");
  console.log("wrote", OUT, R ? "(with eval results)" : "(no eval results yet)");
})().catch((e) => { console.error(e); process.exit(1); });
