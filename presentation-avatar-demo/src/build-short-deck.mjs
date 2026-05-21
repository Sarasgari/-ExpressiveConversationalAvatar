import fs from "node:fs/promises";
import path from "node:path";

const {
  Presentation,
  PresentationFile,
  FileBlob,
  column,
  grid,
  panel,
  row,
  text,
  image,
  shape,
  rule,
  fill,
  fixed,
  fr,
  grow,
  hug,
  wrap,
} = await import("@oai/artifact-tool");

const W = 1920;
const H = 1080;
const projectRoot = path.resolve("..");
const outDir = path.resolve("output");
const scratchDir = path.resolve("scratch");
const renderDir = path.join(scratchDir, "short-renders");
const assetDir = path.join(scratchDir, "assets");
const pptxPath = path.join(outDir, "expressive-avatar-short-demo.pptx");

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
  fontSize: 74,
  bold: true,
  color: C.ink,
  lineHeight: 1.03,
};

const h2Style = {
  fontFace: "Aptos Display",
  fontSize: 50,
  bold: true,
  color: C.ink,
  lineHeight: 1.08,
};

const bodyStyle = {
  fontFace: "Aptos",
  fontSize: 29,
  color: C.ink,
  lineHeight: 1.16,
};

const smallStyle = {
  fontFace: "Aptos",
  fontSize: 22,
  color: C.muted,
  lineHeight: 1.18,
};

const labelStyle = {
  fontFace: "Aptos",
  fontSize: 18,
  bold: true,
  color: C.leaf,
  letterSpacing: 0,
};

function screenshot(name) {
  return path.join(projectRoot, "report-screenshots", name);
}

function asset(name) {
  return path.join("scratch", "assets", name);
}

function accentRule(color = C.mango, width = 210) {
  return rule({
    name: "accent-rule",
    width: fixed(width),
    stroke: color,
    weight: 7,
  });
}

function bullet(textValue, color = C.ink) {
  return row(
    { name: "bullet-row", width: fill, height: hug, gap: 18, align: "start" },
    [
      shape({
        name: "bullet-dot",
        width: fixed(12),
        height: fixed(12),
        fill: color,
        borderRadius: "rounded-full",
      }),
      text(textValue, {
        name: "bullet-text",
        width: fill,
        height: hug,
        style: { ...bodyStyle, fontSize: 26, color },
      }),
    ],
  );
}

function addSlide(deck, root, notes) {
  const slide = deck.slides.add();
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
  slide.speakerNotes.setText(notes.trim());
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
        width: wrap(1180),
        height: hug,
        style: { ...smallStyle, fontSize: 24 },
      }),
    ],
  );
}

function step(number, title, detail, color) {
  return row(
    { name: `demo-step-${number}`, width: fill, height: hug, gap: 20, align: "start" },
    [
      panel(
        {
          name: `demo-step-number-${number}`,
          width: fixed(56),
          height: fixed(56),
          fill: color,
          borderRadius: "rounded-full",
          align: "center",
          justify: "center",
        },
        text(String(number), {
          name: `demo-step-number-text-${number}`,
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
        { name: `demo-step-copy-${number}`, width: fill, height: hug, gap: 4 },
        [
          text(title, {
            name: `demo-step-title-${number}`,
            width: fill,
            height: hug,
            style: { ...bodyStyle, fontSize: 28, bold: true },
          }),
          text(detail, {
            name: `demo-step-detail-${number}`,
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 21 },
          }),
        ],
      ),
    ],
  );
}

await fs.mkdir(outDir, { recursive: true });
await fs.mkdir(renderDir, { recursive: true });
await fs.mkdir(assetDir, { recursive: true });

await fs.copyFile(
  screenshot("figure-a1-main-interface.png"),
  path.join(assetDir, "short-main-interface.png"),
);
await fs.copyFile(
  screenshot("figure-a2-chat-interaction.png"),
  path.join(assetDir, "short-chat-interaction.png"),
);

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
      columns: [fr(1.0), fr(1.0)],
      columnGap: 62,
      padding: { x: 92, y: 72 },
    },
    [
      column(
        { name: "cover-copy", width: fill, height: fill, gap: 25, justify: "center" },
        [
          text("FYP DEMO", {
            name: "cover-kicker",
            width: fill,
            height: hug,
            style: { ...labelStyle, color: C.leaf },
          }),
          text("Expressive Conversational Avatar", {
            name: "cover-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.mango, 270),
          text(
            "A lightweight 3D avatar interface for LLM chat, spoken replies, emotion states, persistence, and fallbacks.",
            {
              name: "cover-subtitle",
              width: wrap(770),
              height: hug,
              style: { ...bodyStyle, fontSize: 31, color: C.muted },
            },
          ),
          text("5-minute pitch | 5-minute live demo", {
            name: "cover-context",
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 24, color: C.plum },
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
          path: asset("short-chat-interaction.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Expressive avatar chat interface",
        }),
      ),
    ],
  ),
  `
  Open with one sentence: this is not just a chatbot with a character. It is an expressive avatar interface where one LLM response drives text, voice, and avatar behaviour.
  `,
);

addSlide(
  deck,
  column(
    {
      name: "idea-root",
      width: fill,
      height: fill,
      gap: 50,
      padding: { x: 92, y: 76 },
    },
    [
      titleStack(
        "CORE IDEA",
        "One structured response drives multiple behaviours",
        "The LLM returns reply text plus emotion and avatar state metadata; the browser maps that into speech and 3D avatar motion.",
        C.mango,
      ),
      grid(
        {
          name: "pipeline-root",
          width: fill,
          height: grow(1),
          columns: [fr(1), fixed(72), fr(1), fixed(72), fr(1)],
          columnGap: 20,
          alignItems: "center",
        },
        [
          panel(
            { name: "pipeline-1", width: fill, height: fixed(285), fill: C.paper, padding: 34 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("User message", {
                name: "pipeline-1-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 34, bold: true },
              }),
              text("The chat interface sends conversation context to the API route.", {
                name: "pipeline-1-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 24 },
              }),
            ]),
          ),
          text(">", {
            name: "pipeline-arrow-1",
            width: hug,
            height: hug,
            style: { ...titleStyle, fontSize: 48, color: C.mango },
          }),
          panel(
            { name: "pipeline-2", width: fill, height: fixed(285), fill: C.paper, padding: 34 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("LLM metadata", {
                name: "pipeline-2-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 34, bold: true },
              }),
              text("Validated reply, emotion, and avatarState values.", {
                name: "pipeline-2-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 24 },
              }),
            ]),
          ),
          text(">", {
            name: "pipeline-arrow-2",
            width: hug,
            height: hug,
            style: { ...titleStyle, fontSize: 48, color: C.leaf },
          }),
          panel(
            { name: "pipeline-3", width: fill, height: fixed(285), fill: C.paper, padding: 34 },
            column({ width: fill, height: fill, gap: 14, justify: "center" }, [
              text("Avatar + voice", {
                name: "pipeline-3-title",
                width: fill,
                height: hug,
                style: { ...bodyStyle, fontSize: 34, bold: true },
              }),
              text("VRM expression, body state, TTS playback, and talking state.", {
                name: "pipeline-3-body",
                width: fill,
                height: hug,
                style: { ...smallStyle, fontSize: 24 },
              }),
            ]),
          ),
        ],
      ),
      text("Design choice: lightweight, state-based expression instead of claiming full emotional intelligence.", {
        name: "scope-note",
        width: fill,
        height: hug,
        style: { ...smallStyle, fontSize: 24, color: C.plum },
      }),
    ],
  ),
  `
  This is the main technical contribution. Emphasise that the metadata is constrained and explainable, then mapped to visible states.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "demo-root",
      width: fill,
      height: fill,
      columns: [fr(0.9), fr(1.1)],
      columnGap: 64,
      padding: { x: 92, y: 74 },
    },
    [
      column(
        { name: "demo-copy", width: fill, height: fill, gap: 25, justify: "center" },
        [
          text("Live demo route", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 70 },
          }),
          accentRule(C.leaf, 220),
          step(1, "Start with a normal chat", "Show thinking, response text, voice, and talking state.", C.mango),
          step(2, "Trigger empathy", "Use a nervous-presentation prompt to show supportive expression.", C.leaf),
          step(3, "Trigger celebration", "Use a project-completion prompt to show body-state mapping.", C.blue),
          step(4, "Show controls", "Voice, avatar visibility, reduced motion, dashboard, and avatar choice.", C.plum),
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
          path: asset("short-main-interface.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Main avatar assistant interface",
        }),
      ),
    ],
  ),
  `
  Keep this slide as your timing guide. The app should already be open, and the demo prompts should be rehearsed beforehand.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "evidence-root",
      width: fill,
      height: fill,
      columns: [fr(1), fr(1)],
      columnGap: 72,
      padding: { x: 92, y: 76 },
    },
    [
      column(
        { name: "evidence-left", width: fill, height: fill, gap: 27, justify: "center" },
        [
          text("Evidence and Q&A", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 70 },
          }),
          accentRule(C.blue, 220),
          text(
            "The artefact is a full-stack web app, not only a visual prototype.",
            {
              name: "evidence-claim",
              width: wrap(760),
              height: hug,
              style: { ...bodyStyle, fontSize: 34, bold: true },
            },
          ),
          column(
            { name: "checks-list", width: fill, height: hug, gap: 16 },
            [
              bullet("Lint, typecheck, tests, build, and E2E checks passed", C.ink),
              bullet("Auth, sessions, persistence, preferences, and fallbacks are covered", C.ink),
              bullet("Known limits: approximate emotion, procedural lip-sync, API dependency", C.ink),
            ],
          ),
        ],
      ),
      column(
        { name: "qa-right", width: fill, height: fill, gap: 24, justify: "center" },
        [
          text("Strong closing line", {
            name: "closing-label",
            width: fill,
            height: hug,
            style: { ...labelStyle, color: C.plum },
          }),
          text(
            "The key contribution is the structured pipeline connecting LLM output to expressive avatar behaviour.",
            {
              name: "closing-quote",
              width: fill,
              height: hug,
              style: { ...h2Style, fontSize: 48, color: C.leaf },
            },
          ),
          panel(
            {
              name: "qa-prompts-panel",
              width: fill,
              height: hug,
              fill: C.paper,
              line: { color: C.soft, width: 2 },
              padding: { x: 34, y: 28 },
            },
            column(
              { name: "qa-prompts", width: fill, height: hug, gap: 15 },
              [
                text("Likely questions", {
                  name: "qa-prompts-title",
                  width: fill,
                  height: hug,
                  style: { ...bodyStyle, fontSize: 27, bold: true },
                }),
                bullet("Why structured metadata?", C.ink),
                bullet("How does voice sync with the avatar?", C.ink),
                bullet("How did you evaluate it without participants?", C.ink),
              ],
            ),
          ),
        ],
      ),
    ],
  ),
  `
  End with the contribution and be ready to discuss limitations honestly. Mention that future work should include a participant study against a text-only chatbot baseline.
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
  await fs.writeFile(path.join(renderDir, `slide-${String(i + 1).padStart(2, "0")}.png`), bytes);
}

const saved = await FileBlob.load(pptxPath);
const reloaded = await PresentationFile.importPptx(saved);
for (let i = 0; i < reloaded.slides.count; i += 1) {
  const slide = reloaded.slides.getItem(i);
  const png = await slide.export({ format: "png" });
  const bytes = Buffer.from(await png.arrayBuffer());
  await fs.writeFile(path.join(renderDir, `pptx-slide-${String(i + 1).padStart(2, "0")}.png`), bytes);
}

const layout = await deck.export({ format: "layout" });
await fs.writeFile(
  path.join(scratchDir, "short-layout.json"),
  JSON.stringify(layout, null, 2),
  "utf8",
);

console.log(
  JSON.stringify(
    {
      pptxPath,
      sourceRenders: path.join(renderDir, "slide-*.png"),
      pptxRenders: path.join(renderDir, "pptx-slide-*.png"),
      slides: deck.slides.count,
    },
    null,
    2,
  ),
);
