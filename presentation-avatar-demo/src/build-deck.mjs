import fs from "node:fs/promises";
import path from "node:path";

const {
  Presentation,
  PresentationFile,
  FileBlob,
  row,
  column,
  grid,
  panel,
  text,
  image,
  shape,
  rule,
  fill,
  hug,
  fixed,
  wrap,
  grow,
  fr,
  auto,
} = await import("@oai/artifact-tool");

const W = 1920;
const H = 1080;
const projectRoot = path.resolve("..");
const outDir = path.resolve("output");
const scratchDir = path.resolve("scratch");
const assetDir = path.join(scratchDir, "assets");
const pptxPath = path.join(outDir, "output.pptx");

const C = {
  ink: "#17211D",
  cream: "#FBF5E9",
  paper: "#FFFDF8",
  mango: "#F28C38",
  mint: "#77D7BF",
  leaf: "#2F7D62",
  blue: "#2E6FBB",
  plum: "#6B4B7A",
  soft: "#E8DDCD",
  muted: "#5E6B64",
  white: "#FFFFFF",
};

const titleStyle = {
  fontFace: "Aptos Display",
  fontSize: 66,
  bold: true,
  color: C.ink,
  lineHeight: 1.02,
};

const h2Style = {
  fontFace: "Aptos Display",
  fontSize: 48,
  bold: true,
  color: C.ink,
  lineHeight: 1.08,
};

const bodyStyle = {
  fontFace: "Aptos",
  fontSize: 28,
  color: C.ink,
  lineHeight: 1.18,
};

const labelStyle = {
  fontFace: "Aptos",
  fontSize: 18,
  bold: true,
  color: C.leaf,
  letterSpacing: 0,
};

const smallStyle = {
  fontFace: "Aptos",
  fontSize: 19,
  color: C.muted,
  lineHeight: 1.18,
};

function screenshot(name) {
  return path.join(projectRoot, "report-screenshots", name);
}

function asset(name) {
  return path.join("scratch", "assets", name);
}

function accentRule(color = C.mango, width = 190) {
  return rule({ name: "accent-rule", width: fixed(width), stroke: color, weight: 7 });
}

function bullet(textValue, color = C.ink) {
  return row(
    { name: "bullet-row", width: fill, height: hug, gap: 18, align: "start" },
    [
      shape({
        name: "bullet-dot",
        width: fixed(13),
        height: fixed(13),
        fill: color,
        borderRadius: "rounded-full",
      }),
      text(textValue, {
        name: "bullet-text",
        width: fill,
        height: hug,
        style: { ...bodyStyle, fontSize: 25, color },
      }),
    ],
  );
}

function numbered(n, title, detail, color) {
  return row(
    { name: `step-${n}`, width: fill, height: hug, gap: 22, align: "start" },
    [
      panel(
        {
          name: `step-number-${n}`,
          width: fixed(58),
          height: fixed(58),
          fill: color,
          borderRadius: "rounded-full",
          align: "center",
          justify: "center",
        },
        text(String(n), {
          name: `step-number-text-${n}`,
          width: hug,
          height: hug,
          style: {
            fontFace: "Aptos Display",
            fontSize: 28,
            bold: true,
            color: C.white,
          },
        }),
      ),
      column(
        { name: `step-copy-${n}`, width: fill, height: hug, gap: 4 },
        [
          text(title, {
            name: `step-title-${n}`,
            width: fill,
            height: hug,
            style: { ...bodyStyle, fontSize: 28, bold: true },
          }),
          text(detail, {
            name: `step-detail-${n}`,
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 21 },
          }),
        ],
      ),
    ],
  );
}

function noteSlide(slide, notes) {
  slide.speakerNotes.setText(notes.trim());
}

function addSlide(presentation, root, notes) {
  const slide = presentation.slides.add();
  slide.compose(
    panel(
      {
        name: "slide-background",
        width: fill,
        height: fill,
        fill: C.cream,
        padding: 0,
      },
      root,
    ),
    {
      frame: { left: 0, top: 0, width: W, height: H },
      baseUnit: 8,
    },
  );
  noteSlide(slide, notes);
  return slide;
}

function titleStack(kicker, title, subtitle, color = C.mango) {
  return column(
    { name: "title-stack", width: fill, height: hug, gap: 18 },
    [
      text(kicker, {
        name: "kicker",
        width: fill,
        height: hug,
        style: { ...labelStyle, color },
      }),
      text(title, {
        name: "slide-title",
        width: fill,
        height: hug,
        style: h2Style,
      }),
      text(subtitle, {
        name: "slide-subtitle",
        width: wrap(1160),
        height: hug,
        style: { ...smallStyle, fontSize: 24 },
      }),
    ],
  );
}

await fs.mkdir(outDir, { recursive: true });
await fs.mkdir(path.join(scratchDir, "renders"), { recursive: true });
await fs.mkdir(assetDir, { recursive: true });

await fs.copyFile(screenshot("figure-a1-main-interface.png"), path.join(assetDir, "main-interface.png"));
await fs.copyFile(screenshot("figure-a2-chat-interaction.png"), path.join(assetDir, "chat-interaction.png"));

const deck = Presentation.create({
  slideSize: { width: W, height: H },
});

addSlide(
  deck,
  grid(
    {
      name: "cover-root",
      width: fill,
      height: fill,
      columns: [fr(1.05), fr(0.95)],
      rows: [fr(1)],
      columnGap: 54,
      padding: { x: 92, y: 72 },
    },
    [
      column(
        { name: "cover-copy", width: fill, height: fill, gap: 24, justify: "center" },
        [
          text("FYP DEMO PITCH", {
            name: "cover-kicker",
            width: fill,
            height: hug,
            style: { ...labelStyle, color: C.leaf },
          }),
          text("Expressive Conversational Avatar", {
            name: "cover-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 76 },
          }),
          accentRule(C.mango, 260),
          text(
            "A lightweight 3D avatar interface for LLM chat: structured emotion metadata, spoken replies, persistence, preferences, and fallbacks.",
            {
              name: "cover-subtitle",
              width: wrap(760),
              height: hug,
              style: { ...bodyStyle, fontSize: 30, color: C.muted },
            },
          ),
          text("5-minute pitch + 5-minute live demo", {
            name: "cover-context",
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 22, color: C.plum },
          }),
        ],
      ),
      panel(
        {
          name: "cover-image-frame",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "cover-screenshot",
          path: asset("chat-interaction.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Main expressive avatar chat interface",
        }),
      ),
    ],
  ),
  `
  Open by framing the project in one sentence: this is not just a chatbot, it is an expressive avatar interface for LLM interaction.
  Keep this slide to around 30 seconds.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "problem-root",
      width: fill,
      height: fill,
      columns: [fr(0.9), fr(1.1)],
      columnGap: 74,
      padding: { x: 92, y: 76 },
    },
    [
      column(
        { name: "left", width: fill, height: fill, gap: 22, justify: "center" },
        [
          text("Why this project exists", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 70 },
          }),
          accentRule(C.blue, 230),
          text(
            "Text-only chatbots can be useful but emotionally flat. The project explores whether visible avatar behaviour can make LLM interaction feel more engaging, natural, and communicative.",
            {
              name: "problem-claim",
              width: wrap(690),
              height: hug,
              style: { ...bodyStyle, fontSize: 31 },
            },
          ),
        ],
      ),
      column(
        { name: "right", width: fill, height: fill, gap: 30, justify: "center" },
        [
          panel(
            {
              name: "question-band",
              width: fill,
              height: hug,
              fill: C.paper,
              line: { color: C.soft, width: 2 },
              padding: { x: 34, y: 28 },
            },
            column(
              { name: "question-copy", width: fill, height: hug, gap: 12 },
              [
                text("Research question", {
                  name: "research-label",
                  width: fill,
                  height: hug,
                  style: { ...labelStyle, color: C.plum },
                }),
                text(
                  "To what extent can a lightweight expressive avatar improve perceived engagement, naturalness, and usability?",
                  {
                    name: "research-question",
                    width: fill,
                    height: hug,
                    style: { ...bodyStyle, fontSize: 34, bold: true },
                  },
                ),
              ],
            ),
          ),
          column(
            { name: "scope-list", width: fill, height: hug, gap: 18 },
            [
              bullet("State-based expression rather than full emotional intelligence", C.ink),
              bullet("Procedural mouth movement rather than phoneme-perfect lip-sync", C.ink),
              bullet("Browser-based VRM avatar rather than heavyweight digital human pipeline", C.ink),
            ],
          ),
        ],
      ),
    ],
  ),
  `
  Explain the problem and scope. Important phrase: I deliberately kept it lightweight and explainable rather than overclaiming emotional understanding.
  `,
);

addSlide(
  deck,
  column(
    {
      name: "system-root",
      width: fill,
      height: fill,
      gap: 44,
      padding: { x: 92, y: 74 },
    },
    [
      titleStack(
        "KEY TECHNICAL IDEA",
        "One AI response drives text, voice, and avatar state",
        "The backend asks for structured reply metadata, then the frontend maps it to visible behaviour.",
        C.mango,
      ),
      grid(
        {
          name: "pipeline",
          width: fill,
          height: fill,
          columns: [fr(1), auto, fr(1), auto, fr(1), auto, fr(1)],
          columnGap: 24,
          alignItems: "center",
        },
        [
          panel(
            { name: "pipe-1", width: fill, height: fixed(250), fill: C.paper, padding: 28 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("User message", {
                name: "pipe-1-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 31, bold: true },
              }),
              text("The chat interface sends conversation context to /api/chat.", {
                name: "pipe-1-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 22 },
              }),
            ]),
          ),
          text(">", { name: "arrow-1", width: hug, height: hug, style: { ...titleStyle, fontSize: 46, color: C.mango } }),
          panel(
            { name: "pipe-2", width: fill, height: fixed(250), fill: C.paper, padding: 28 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("Structured LLM output", {
                name: "pipe-2-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 31, bold: true },
              }),
              text("Reply text plus emotion and avatarState metadata.", {
                name: "pipe-2-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 22 },
              }),
            ]),
          ),
          text(">", { name: "arrow-2", width: hug, height: hug, style: { ...titleStyle, fontSize: 46, color: C.leaf } }),
          panel(
            { name: "pipe-3", width: fill, height: fixed(250), fill: C.paper, padding: 28 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("Voice pipeline", {
                name: "pipe-3-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 31, bold: true },
              }),
              text("Chunked TTS, audio queue, transcript reveal, provider fallback.", {
                name: "pipe-3-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 22 },
              }),
            ]),
          ),
          text(">", { name: "arrow-3", width: hug, height: hug, style: { ...titleStyle, fontSize: 46, color: C.blue } }),
          panel(
            { name: "pipe-4", width: fill, height: fixed(250), fill: C.paper, padding: 28 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("VRM avatar", {
                name: "pipe-4-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 31, bold: true },
              }),
              text("Emotion, body state, blink, idle motion, and mouth movement.", {
                name: "pipe-4-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 22 },
              }),
            ]),
          ),
        ],
      ),
    ],
  ),
  `
  This is the core implementation slide. Keep it simple: one response object becomes reply text, voice playback, and avatar behaviour.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "demo-root",
      width: fill,
      height: fill,
      columns: [fr(0.88), fr(1.12)],
      columnGap: 64,
      padding: { x: 92, y: 74 },
    },
    [
      column(
        { name: "demo-copy", width: fill, height: fill, gap: 26, justify: "center" },
        [
          text("Live demo route", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 70 },
          }),
          accentRule(C.leaf, 210),
          numbered(1, "Show the main interface", "Avatar stage, chat panel, status, settings, sign-in.", C.mango),
          numbered(2, "Send a friendly prompt", "Demonstrate text response, spoken reply, and talking state.", C.leaf),
          numbered(3, "Trigger empathy or celebration", "Show emotion/body mapping instead of static chatbot output.", C.blue),
          numbered(4, "Open preferences/dashboard", "Voice, reduced motion, avatar hiding, account/persistence.", C.plum),
        ],
      ),
      panel(
        {
          name: "demo-image-frame",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "demo-screenshot",
          path: asset("chat-interaction.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Chat interaction with avatar assistant",
        }),
      ),
    ],
  ),
  `
  This slide is your run sheet. Do not spend long explaining it in the pitch; use it to make the live demo feel deliberate and timed.
  `,
);

addSlide(
  deck,
  column(
    {
      name: "evidence-root",
      width: fill,
      height: fill,
      gap: 34,
      padding: { x: 92, y: 74 },
    },
    [
      titleStack(
        "ENGINEERING EVIDENCE",
        "The artefact is more than a visual prototype",
        "The implementation includes production-style reliability features and automated verification.",
        C.blue,
      ),
      grid(
        {
          name: "evidence-grid",
          width: fill,
          height: fill,
          columns: [fr(1), fr(1)],
          columnGap: 82,
          alignItems: "start",
        },
        [
          column(
            { name: "robustness-column", width: fill, height: hug, gap: 22 },
            [
              text("Robustness built into the app", {
                name: "robustness-title",
                width: fill,
                height: hug,
                style: { ...h2Style, fontSize: 38 },
              }),
              accentRule(C.blue, 170),
              bullet("Signed guest and account sessions, with guest-to-user conversation migration", C.ink),
              bullet("Origin checks, input validation, request IDs, rate limits, and daily guest limits", C.ink),
              bullet("ElevenLabs to OpenAI TTS fallback, WebGL/model fallback, and storage fallback", C.ink),
              bullet("Preferences for voice, avatar visibility, reduced motion, compact layout, and avatar choice", C.ink),
            ],
          ),
          column(
            { name: "verification-column", width: fill, height: hug, gap: 22 },
            [
              text("Verification evidence", {
                name: "verification-title",
                width: fill,
                height: hug,
                style: { ...h2Style, fontSize: 38 },
              }),
              accentRule(C.mango, 170),
              text("Latest checks passed", {
                name: "checks-label",
                width: fill,
                height: hug,
                style: { ...labelStyle, color: C.plum },
              }),
              bullet("npm run lint", C.ink),
              bullet("npm run typecheck", C.ink),
              bullet("npm test", C.ink),
              bullet("npm run build", C.ink),
              bullet("npm run test:e2e", C.ink),
              text(
                "The E2E suite also helped catch a real logout/session-boundary issue, which was fixed before final evaluation.",
                {
                  name: "e2e-note",
                  width: wrap(720),
                  height: hug,
                  style: { ...smallStyle, fontSize: 22, color: C.plum },
                },
              ),
            ],
          ),
        ],
      ),
    ],
  ),
  `
  Use this to reassure assessors that the project is engineered. Mention one concrete test discovery if asked: E2E testing exposed a logout/session-boundary issue, which was fixed.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "qa-root",
      width: fill,
      height: fill,
      columns: [fr(1.05), fr(0.95)],
      columnGap: 62,
      padding: { x: 92, y: 74 },
    },
    [
      column(
        { name: "qa-left", width: fill, height: fill, gap: 28, justify: "center" },
        [
          text("What I want you to remember", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 66 },
          }),
          accentRule(C.plum, 240),
          text(
            "The project demonstrates a practical, explainable way to connect LLM output to an expressive browser-based avatar without building an oversized digital-human system.",
            {
              name: "closing-claim",
              width: wrap(760),
              height: hug,
              style: { ...bodyStyle, fontSize: 34, bold: true },
            },
          ),
          text("Ready for demo and Q&A", {
            name: "closing-tag",
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 25, color: C.leaf },
          }),
        ],
      ),
      column(
        { name: "qa-right", width: fill, height: fill, gap: 24, justify: "center" },
        [
          text("Good Q&A topics to invite", {
            name: "qa-title",
            width: fill,
            height: hug,
            style: { ...h2Style, fontSize: 40 },
          }),
          bullet("Why structured metadata rather than post-hoc emotion detection?", C.ink),
          bullet("How is speech coordinated with the avatar?", C.ink),
          bullet("What happens when TTS, WebGL, storage, or the model fails?", C.ink),
          bullet("What would improve with more time?", C.ink),
        ],
      ),
    ],
  ),
  `
  End confidently and then move into the live demo. For Q&A, be honest about limitations: approximate emotion mapping, procedural lip-sync, API dependency, and scope boundaries.
  `,
);

const imageHydration = await Promise.all(
  deck.getPendingImageHydrationRequests().map(async (request) => ({
    assetId: request.assetId,
    contentType: request.contentType || "image/png",
    data: await fs.readFile(path.resolve(request.uri)),
  })),
);
deck.hydrateImageAssets(imageHydration);

const pptxBlob = await PresentationFile.exportPptx(deck);
await pptxBlob.save(pptxPath);

for (let i = 0; i < deck.slides.count; i += 1) {
  const slide = deck.slides.getItem(i);
  const png = await slide.export({ format: "png" });
  const bytes = Buffer.from(await png.arrayBuffer());
  await fs.writeFile(path.join(scratchDir, "renders", `slide-${String(i + 1).padStart(2, "0")}.png`), bytes);
}

const saved = await FileBlob.load(pptxPath);
const reloaded = await PresentationFile.importPptx(saved);
for (let i = 0; i < reloaded.slides.count; i += 1) {
  const slide = reloaded.slides.getItem(i);
  const png = await slide.export({ format: "png" });
  const bytes = Buffer.from(await png.arrayBuffer());
  await fs.writeFile(path.join(scratchDir, "renders", `pptx-slide-${String(i + 1).padStart(2, "0")}.png`), bytes);
}

const layout = await deck.export({ format: "layout" });
await fs.writeFile(path.join(scratchDir, "layout.json"), JSON.stringify(layout, null, 2), "utf8");

console.log(JSON.stringify({
  pptxPath,
  sourceRenders: path.join(scratchDir, "renders", "slide-*.png"),
  pptxRenders: path.join(scratchDir, "renders", "pptx-slide-*.png"),
  slides: deck.slides.count,
}, null, 2));
