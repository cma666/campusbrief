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
const cmpFile = path.join(here, "..", "eval", "method-comparison.json");
const M = fs.existsSync(cmpFile) ? JSON.parse(fs.readFileSync(cmpFile, "utf8")) : null;
const heldFile = path.join(here, "..", "eval", "method-comparison-heldout.json");
const MH = fs.existsSync(heldFile) ? JSON.parse(fs.readFileSync(heldFile, "utf8")) : null;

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

  const note = (s, part, text) => s.addNotes("[" + part + "] " + text);
  const PARTS = team.parts.map((p, i) => `Part ${i + 1} · ${p.title}` + (p.speaker ? " · " + p.speaker : ""));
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
  let s = pres.addSlide({ masterName: "DARK", sectionTitle: "Part 1 · Problem & data" });
  s.addText("CampusBrief", { placeholder: "title" });
  s.addText("Turning a flooded school inbox into a verified, actionable brief", { placeholder: "body" });
  txt(s, "GE2340 Artificial Intelligence: Past, Present, and Future  ·  Group 13  ·  Semester A 2026/27", { x: 0.6, y: 3.45, w: 8.8, h: 0.3, fontSize: 12, color: "9EA3B8" });
  txt(s, team.members.map((m) => ({ text: m, options: { breakLine: false } })).reduce((a, r, i) => (i ? a.concat([{ text: "   ·   ", options: { color: "5D6380" } }, r]) : [r]), []), { x: 0.6, y: 4.2, w: 8.8, h: 0.4, fontSize: 15, bold: true, color: C.background1 });
  // four lane chips as a visual signature
  Object.values(CAT).forEach((c, i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6 + i * 1.55, y: 0.6, w: 1.4, h: 0.36, rectRadius: 0.18, fill: { color: c.color }, line: { color: c.color }, objectName: "chip" + i });
    txt(s, c.label, { x: 0.6 + i * 1.55, y: 0.6, w: 1.4, h: 0.36, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle" });
  });
  note(s, PARTS[0], "Hello, we are Group 13. Our project is CampusBrief, an Outlook add-in that uses a large language model to read the school emails a student selects and turn them into a short brief, sorted into four lanes, with verified dates that can go into a planner. We will present in four parts: the problem and the data we collected, the three approaches we compared, a live demo, and finally the strengths and limitations.");

  // ================= 2. Problem =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 1 · Problem & data" });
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
  note(s, PARTS[0], "We collected the last 100 emails from one member's school inbox. That is about eleven a day. Forty-three of them ask the student to register for something before a cutoff, and forty-five repeat a subject that already arrived, mostly Canvas sending the same notice twice. The important actions are buried inside long digests, so they are easy to miss.");

  // ================= 3. Inbox composition =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 1 · Problem & data" });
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
  note(s, PARTS[0], "We labelled every email by hand. Almost half are activities, and most of those need a registration before a cutoff that is different from the event date. Only fourteen are real assignments. Grade releases look like assignments but need no action. CAP digests mix many announcements with many dates. These observations shaped our design.");

  // ================= 10. Evaluation setup =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 1 · Problem & data" });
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
  txt(s, "Labels were first drafted with AI help, then reviewed by us. Dev: 100 emails from one inbox; held-out: 165 from two other members. Still small: feasibility, not a benchmark.", { x: 7.15, y: 1.75, w: 2.2, h: 2.75, fontSize: 12, color: C.text2 });
  note(s, PARTS[0], "To measure quality, we built a labelled test set from the hundred real emails. For every email we recorded the correct lane, the main action, whether a signup is needed, and the event or due date. We then ran the exact same prompt and validator that the add-in uses, ten emails per call. One caveat: our labels were drafted with AI help and then reviewed by us, and the set is small and from one inbox, so these numbers show feasibility rather than a benchmark.");

  // ================= 5. AI task formulation =================
  pres.addSection({ title: "Part 2 · Three approaches" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 2 · Three approaches" });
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
  note(s, PARTS[1], "We framed the problem as three NLP tasks at once: classify each email into one of four lanes, extract the action, signup flag and event date, and write a one-sentence summary. The input is only the subject, the time and the first three thousand characters of the body. The output is a strict JSON card. Importantly, the model must quote the date exactly as written, not rewrite it. That makes it checkable.");

  // ================= 6. Three approaches (Phase 1) =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 2 · Three approaches" });
  s.addText("Three approaches from our Phase 1 proposal", { placeholder: "title" });
  const approaches = [
    ["A", "Traditional ML + rules", "A classifier learns the lanes from labelled emails; keyword and date rules handle signup and deadlines.", "Cheap, runs locally", "Needs many labelled emails; brittle wording", H.accent3, "Cog"],
    ["B", "Prompted LLM", "DeepSeek reads each email with written instructions and returns a JSON card. No training.", "Handles any wording", "May invent details or confuse dates", H.accent2, "BrainCircuit"],
    ["C", "LLM + rule checking", "Same as B, then our code checks every card against the original email before anything is saved.", "B's flexibility, plus a safety net", "More code; cannot catch every error", H.accent1, "ShieldCheck"],
  ];
  for (const [i, [k, h, b, pro, con, col, ic]] of approaches.entries()) {
    const x = 0.5 + i * 3.05;
    box(s, x, 1.2, 2.85, 3.7, i === 2 ? "FBE7EF" : H.lt2);
    await badge(s, ic, col, x + 0.25, 1.4, 0.55);
    txt(s, k, { x: x + 0.95, y: 1.4, w: 0.6, h: 0.55, fontSize: 28, bold: true, color: col, fontFace: "Arial", valign: "middle" });
    if (i === 2) {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 1.55, y: 1.52, w: 1.1, h: 0.32, rectRadius: 0.16, fill: { color: H.accent1 }, line: { color: H.accent1 }, objectName: "preferred chip" });
      txt(s, "Preferred", { x: x + 1.55, y: 1.52, w: 1.1, h: 0.32, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle" });
    }
    txt(s, h, { x: x + 0.25, y: 2.1, w: 2.4, h: 0.35, fontSize: 15, bold: true });
    txt(s, b, { x: x + 0.25, y: 2.5, w: 2.4, h: 1.15, fontSize: 12, color: C.text2 });
    txt(s, [{ text: "+ ", options: { bold: true, color: H.accent5 } }, { text: pro, options: { breakLine: true } }, { text: "– ", options: { bold: true, color: H.accent6 } }, { text: con }], { x: x + 0.25, y: 3.75, w: 2.4, h: 1.0, fontSize: 12, paraSpaceAfter: 4 });
  }
  note(s, PARTS[1], "In Phase 1 we proposed three approaches. A is traditional machine learning: a classifier trained on labelled emails, plus keyword and date rules. B is a prompted large language model: DeepSeek reads each email with written instructions, with no training at all. C is our preferred design: the same model as B, but our own code checks every card against the original email before it is saved. In the proposal we promised to compare all three on the same test emails, so that is what we did.");

  // ================= 6b. Method comparison (held-out) =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 2 · Three approaches" });
  s.addText("CampusBrief vs just calling the API", { placeholder: "title" });
  if (MH && MH.B0) {
    const rows = [["A  ML + rules", MH.A, H.accent3], ["Plain API call", MH.B0, H.accent2], ["B  our prompt", MH.B, "9DB8EE"], ["C  CampusBrief", MH.C, H.accent1]];
    s.addChart(pres.charts.BAR, [{ name: "Lane accuracy", labels: rows.map((r) => r[0]), values: rows.map((r) => Math.round(r[1].accuracy * 100)) }], {
      x: 0.4, y: 1.15, w: 5.6, h: 3.75, barDir: "col", barGapWidthPct: 45, objectName: "method comparison chart",
      chartColors: rows.map((r) => r[2]), varyColors: true, showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: '0"%"',
      catAxisLabelColor: H.dk2, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMaxVal: 100, valAxisMinVal: 0,
      valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: `Lane accuracy on ${MH.n} emails we had never seen`, titleFontSize: 12, titleColor: H.dk2, titleFontFace: "+mn-lt",
    });
  }
  const pp = (m) => Math.round(m.accuracy * 100);
  const findings = (MH && MH.B0) ? [
    [`+${pp(MH.C) - pp(MH.B0)} points over the plain API`, `${pp(MH.B0)}% → ${pp(MH.C)}%. The gain comes from our prompt design; the checks keep it and add safety.`],
    ["A cleaner planner", `Plain API put a date on ${MH.B0.extra.placed} emails, ${MH.B0.extra.placedOnNonEvent} of them notices. CampusBrief: ${MH.C.extra.placed} and ${MH.C.extra.placedOnNonEvent}.`],
    ["Where the plain API wins", `Signup ${MH.B0.signup.correct} vs ${MH.C.signup.correct} of ${MH.C.signup.n}. Labellers chose the signup deadline as the date; we show the event date.`],
  ] : [];
  findings.forEach(([h, b], i) => {
    const y = 1.2 + i * 1.22;
    box(s, 6.2, y, 3.3, 1.08, i === 0 ? "FBE7EF" : H.lt2);
    txt(s, h, { x: 6.4, y: y + 0.1, w: 2.95, h: 0.3, fontSize: 14, bold: true });
    txt(s, b, { x: 6.4, y: y + 0.42, w: 2.95, h: 0.62, fontSize: 11, color: C.text2 });
  });
  note(s, PARTS[1], (MH && MH.B0) ? `To test the three approaches fairly, we designed everything on our first hundred emails and tested once on ${MH.n} new emails labelled by two teammates. We also added the baseline most students would use: just calling the API with a plain prompt and no rules. That plain API call got ${pp(MH.B0)} percent of lanes right. CampusBrief got ${pp(MH.C)} percent, ${pp(MH.C) - pp(MH.B0)} points higher, and traditional machine learning only ${pp(MH.A)} percent. The gain comes from our prompt design: our prompt alone, B, already reaches ${pp(MH.B)} percent, and our checking layer keeps that accuracy while making the planner safer. The plain API put a date on ${MH.B0.extra.placed} emails, including ${MH.B0.extra.placedOnNonEvent} plain notices; CampusBrief put ${MH.C.extra.placed}, with only ${MH.C.extra.placedOnNonEvent} on notices. To be fair, the plain API was slightly better on the signup flag, ${MH.B0.signup.correct} versus ${MH.C.signup.correct}. And when we checked the labels, our teammates had written the signup deadline as an activity's date, while we show the event date. Students clearly care about both, so showing both is our next step.` : "Comparison pending.");

  // ================= 8. Verification =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 2 · Three approaches" });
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
  note(s, PARTS[1], "This slide is the heart of our project. A language model can hallucinate, so we never trust its output directly. Six checks run on every brief. Every email must get exactly one card. A date only reaches the planner if the model quoted it word for word from the email. Dates next to words like apply by, deadline or cancelled are rejected as event dates. A person's full name must appear in that same email. Grade releases are moved to Notifications. And the prompt tells the model to treat email text as data, which defends against prompt injection. If a check fails, the student sees an error and can retry; we never show an unverified answer.");

  // ================= 9. Worked example =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 2 · Three approaches" });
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
  note(s, PARTS[1], "Here is a real example from our inbox. The email has two dates: the application cutoff on 13 November and the trip itself on 21 to 22 December. A careless summary would put 13 November in the calendar as the event. Our validator checks the words around the quoted date; because 13 November follows the word by, it can never become the event date. In our test run the model chose the trip date, not the cutoff. Our first version put it on 22 rather than 21 December; we found and fixed that bug during evaluation, as we will show later. The trip date is accepted, shown as a dashed tentative marker, and becomes solid only after the student confirms they registered.");

  // ================= 4. Solution flow =================
  pres.addSection({ title: "Part 3 · Live demo" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 3 · Live demo" });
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
  note(s, PARTS[2], "Here is the whole workflow. The student selects up to ten emails and opens CampusBrief. The model writes one card per email. Then, and this is the key part, our own code checks every card against the original email. Only what passes appears in the brief, sorted into four lanes, and verified dates can be added to the planner. Let me show how it is built, and then run it live.");

  // ================= 7. Architecture =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 3 · Live demo" });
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
  note(s, PARTS[2], "This is the architecture. The add-in runs inside Outlook on the web and reads only the emails the student selected. It sends them to a small Node.js service on the student's own computer, which holds the DeepSeek key in memory only. That service calls DeepSeek and validates the answer before anything is shown. Planner entries never leave the browser. We chose this design because of the privacy issues from our lecture on AI security and ethics: there is no shared server holding other students' email.");

  // ================= Demo =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 3 · Live demo" });
  s.addText("Live demo", { placeholder: "title" });
  const demo = [
    ["Terminal", "Start the local service", "bash Start_CampusBrief.command, enter the DeepSeek key"],
    ["MousePointerClick", "Select 10 emails", "Outlook on the web, newest first, open CampusBrief"],
    ["LayoutList", "Read the brief", "Overview plus one card per email in the four lanes"],
    ["CalendarCheck", "Plan", "Dashed activity → Register → Confirm: solid magenta; Add assignment: blue"],
  ];
  for (const [i, [ic, h, b]] of demo.entries()) {
    const y = 1.2 + i * 0.9;
    await badge(s, ic, H.dk1, 0.5, y + 0.08, 0.55);
    txt(s, h, { x: 1.25, y: y + 0.08, w: 2.6, h: 0.55, fontSize: 16, bold: true, valign: "middle" });
    txt(s, b, { x: 3.9, y: y + 0.08, w: 5.6, h: 0.55, fontSize: 13, color: C.text2, valign: "middle" });
  }
  note(s, PARTS[2], "Now we switch to the live screen. First, start the local service and enter the DeepSeek key. Then in Outlook on the web, select the ten newest emails and open CampusBrief. Show the overview and the four lanes. Then pick an activity with a dashed marker, open Register, come back and confirm, and the marker turns solid magenta. Finally add an assignment to the planner and show the blue marker.");

  // ================= 11. Results headline =================
  pres.addSection({ title: "Part 4 · Pros & limitations" });
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 4 · Pros & limitations" });
  s.addText("What the final version achieves", { placeholder: "title" });
  const falseYes = (R && MH) ? R.signup.falseYes + MH.C.signup.falseYes : null;
  const heads = [
    [MH ? pct(MH.C.accuracy) : pct(null), "lane accuracy", MH && MH.B0 ? `${MH.n} unseen emails · plain API ${pct(MH.B0.accuracy)}` : "pending run", H.dk1],
    [MH ? pct(MH.C.signup.correct / MH.C.signup.n) : pct(null), "signup flag correct", MH ? `${MH.C.signup.correct} of ${MH.C.signup.n} unseen activities` : "pending run", H.accent1],
    [falseYes === null ? "—" : String(falseYes), "invented signups", MH ? `across all ${100 + MH.n} emails` : "pending run", H.accent5],
  ];
  heads.forEach(([big, label, sub, col], i) => {
    const x = 0.5 + i * 3.05;
    box(s, x, 1.2, 2.85, 1.85, H.lt2);
    txt(s, big, { x: x + 0.25, y: 1.3, w: 2.45, h: 0.85, valign: "middle", fit: "none", fontSize: big.length > 5 ? 27 : 44, bold: true, color: col, fontFace: "Arial" });
    txt(s, label, { x: x + 0.25, y: 2.15, w: 2.4, h: 0.35, fontSize: 14, bold: true });
    txt(s, sub, { x: x + 0.25, y: 2.5, w: 2.45, h: 0.45, fontSize: 12, color: C.text2 });
  });
  if (MH) {
    const pc = MH.C.perClass.filter((p) => p.support >= 10);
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
  note(s, PARTS[3], MH
    ? `To sum up the final version: on ${MH.n} emails it had never seen, CampusBrief put ${pct(MH.C.accuracy)} of them in the right lane, against ${MH.B0 ? pct(MH.B0.accuracy) : '?'} for a plain API call. The signup flag was right ${MH.C.signup.correct} of ${MH.C.signup.n} times, and across all ${100 + MH.n} emails it never told a student to register for something that needs no registration. The chart shows each lane on the unseen emails: activities are very reliable, while notifications are the weakest, because many were read as assignments or activities. The next slide looks at the mistakes.`
    : "Results will be filled in after the evaluation run.");

  // ================= 12. Error analysis =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 4 · Pros & limitations" });
  s.addText("Where it still goes wrong", { placeholder: "title" });
  if (R) {
    const a = R.confusion.assignments;
    s.addChart(pres.charts.BAR, [{ name: "Emails", labels: ["Assignments", "Notifications", "Activities"], values: [a.assignments, a.notification, a.activity] }], {
      x: 0.5, y: 1.15, w: 4.3, h: 2.2, barDir: "bar", objectName: "assignment lane chart", catAxisOrientation: "maxMin",
      chartColors: [H.accent2, H.accent3, H.accent1], varyColors: true, showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: H.dk1, dataLabelFontFace: "+mn-lt",
      catAxisLabelColor: H.dk2, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: `First dev run: where the ${R.perClass.find((p) => p.category === "assignments").support} assignment emails went`, titleFontSize: 12, titleColor: H.dk2, titleFontFace: "+mn-lt",
    });
    box(s, 0.5, 3.55, 4.3, 1.35, H.lt2);
    txt(s, [
      { text: `Rules changed ${M ? M.categoryChangedByRules.length : "?"} dev cards, ${MH ? MH.categoryChangedByRules.length : "?"} unseen`, options: { fontSize: 15, bold: true, color: H.dk1, breakLine: true } },
      { text: "The seat-plan rule fixed our own examples but did not transfer. The checks are a safety net, not the source of accuracy.", options: { fontSize: 12, color: H.dk2 } },
    ], { x: 0.75, y: 3.7, w: 3.9, h: 1.1 });
  }
  const errs = team.errorNotes || [];
  txt(s, "What we learned from the mistakes", { x: 5.1, y: 1.2, w: 4.4, h: 0.35, fontSize: 16, bold: true });
  txt(s, errs.length ? errs.map((e, i) => ({ text: e, options: { bullet: true, breakLine: i < errs.length - 1 } })) : [{ text: "Error notes appear here after the evaluation run.", options: { italic: true } }],
    { x: 5.1, y: 1.65, w: 4.4, h: 3.3, fontSize: 13, color: C.text2, paraSpaceAfter: 8 });
  note(s, PARTS[3], "The weakest lane is Assignments. Of the fourteen real assignment emails, only six were caught; six were treated as plain notices and two as activities. Most of these are quiz seat-plan changes and Canvas digests: they look like announcements, but they mean a quiz is coming. The eleven wrong lanes come from only five distinct subjects, because Canvas sends duplicates. Signup was missed three times, but the system never invented a registration. We also found a real bug: our date parser read 21-22 December as only 22 December, so seven multi-day events landed on their last day. Our first scoring script missed it, because it parsed the labels with the same parser. We fixed the parser, added regression tests, and all seven now land on the first day. Checking the scorer itself was a lesson for us. Finally, an honest finding: on this test set our validator never had to change or reject anything, so the accuracy came from the prompt, and the checks are a safety net for the cases we did not see here.");

  // ================= 13. Pros and cons =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 4 · Pros & limitations" });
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
  note(s, PARTS[3], "Is AI the right tool here? On the plus side, it needs no training data, handles any email format, and our verification layer turns hallucinations into visible errors instead of silent mistakes. On the minus side, students need a paid API key and must keep a local service running; email text is sent to a third-party model; Outlook asks for a broader permission than we actually use; and our date rules are hand-written for English.");

  // ================= 14. Limitations & future =================
  s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Part 4 · Pros & limitations" });
  s.addText("Limitations and next steps", { placeholder: "title" });
  const lim = [
    ["Laptop", "Tested on Mac + Chrome only", "Verify Windows and the new Outlook desktop app"],
    ["MousePointerClick", "Manual selection of ≤10 emails", "Auto-brief the newest emails each morning"],
    ["CalendarRange", "Deadline or event date?", "Show both on every activity card; agree one labelling guide"],
    ["Cpu", "Cloud model sees email text", "Try a small local model to keep text on the device"],
  ];
  for (const [i, [ic, a, b]] of lim.entries()) {
    const y = 1.2 + i * 0.93;
    await badge(s, ic, H.dk2, 0.5, y + 0.1, 0.55);
    txt(s, a, { x: 1.25, y: y + 0.1, w: 3.6, h: 0.55, fontSize: 15, bold: true, valign: "middle" });
    s.addImage({ data: await icon("ArrowRight", H.accent3), x: 4.9, y: y + 0.24, w: 0.28, h: 0.28 });
    txt(s, b, { x: 5.4, y: y + 0.1, w: 4.1, h: 0.55, fontSize: 14, color: C.text2, valign: "middle" });
  }
  note(s, PARTS[3], "Our main limitations and what we would do next: we only verified the setup on Mac with Chrome; the student has to select emails by hand; our test set is still small, and our labellers wrote the signup deadline as an activity's date while we show the event date; and a cloud model sees the email text. Next steps would be a morning auto-brief, showing both the signup deadline and the event date on each card, a shared labelling guide, and trying a small local model so text never leaves the laptop.");

  // ================= 15. Close =================
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "Part 4 · Pros & limitations" });
  txt(s, "Let the model read.\nLet code check.", { x: 0.6, y: 0.9, w: 8.8, h: 1.5, fontSize: 38, bold: true, fontFace: "Arial", color: C.background1, valign: "bottom" });
  s.addText("CampusBrief turns a busy inbox into four lanes and a planner you can trust, because no date reaches your calendar without a quote from the original email.", { placeholder: "body" });
  txt(s, "Thank you  ·  Questions?", { x: 0.6, y: 4.2, w: 8.8, h: 0.5, fontSize: 20, bold: true, color: C.background1 });
  note(s, PARTS[3], "To conclude: large language models are good at reading messy email, but they should not be trusted blindly. CampusBrief lets the model read and lets code check, so every date in the planner comes with a quote from the original email. Thank you for watching.");

  await pres.writeFile({ fileName: OUT });
  if (applyTheme) await applyTheme(OUT, THEME);
  else console.warn("PPTX_SKILL not set: theme colours not applied");
  console.log("wrote", OUT, R ? "(with eval results)" : "(no eval results yet)");
})().catch((e) => { console.error(e); process.exit(1); });
