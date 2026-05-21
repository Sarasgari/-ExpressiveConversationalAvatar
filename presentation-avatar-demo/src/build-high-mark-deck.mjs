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
const renderDir = path.join(scratchDir, "high-mark-renders");
const assetDir = path.join(scratchDir, "assets");
const pptxPath = path.join(outDir, "expressive-avatar-high-mark-demo.pptx");

const C = {
  ink: "#17211D",
  cream: "#FBF5E9",
  paper: "#FFFDF8",
  mango: "#F28C38",
  leaf: "#2F7D62",
  blue: "#2E6FBB",
  plum: "#6B4B7A",
  soft: "#E8DDCD",
  muted: "#5E6B64",
  white: "#FFFFFF",
};

const titleStyle = {
  fontFace: "Aptos Display",
  fontSize: 62,
  bold: true,
  color: C.ink,
  lineHeight: 1.04,
};

const h2Style = {
  fontFace: "Aptos Display",
  fontSize: 42,
  bold: true,
  color: C.ink,
  lineHeight: 1.08,
};

const bodyStyle = {
  fontFace: "Aptos",
  fontSize: 24,
  color: C.ink,
  lineHeight: 1.16,
};

const smallStyle = {
  fontFace: "Aptos",
  fontSize: 20,
  color: C.muted,
  lineHeight: 1.16,
};

const labelStyle = {
  fontFace: "Aptos",
  fontSize: 17,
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
  return rule({ name: "accent-rule", width: fixed(width), stroke: color, weight: 6 });
}

function bullet(textValue, color = C.ink, size = 22) {
  return row(
    { name: "bullet-row", width: fill, height: hug, gap: 15, align: "start" },
    [
      shape({
        name: "bullet-dot",
        width: fixed(10),
        height: fixed(10),
        fill: color,
        borderRadius: "rounded-full",
      }),
      text(textValue, {
        name: "bullet-text",
        width: fill,
        height: hug,
        style: { ...bodyStyle, fontSize: size, color },
      }),
    ],
  );
}

function infoPanel(title, lines, color = C.leaf) {
  return panel(
    {
      name: "info-panel",
      width: fill,
      height: hug,
      fill: C.paper,
      line: { color: C.soft, width: 2 },
      padding: { x: 26, y: 22 },
    },
    column(
      { name: "info-copy", width: fill, height: hug, gap: 12 },
      [
        text(title, {
          name: "info-title",
          width: fill,
          height: hug,
          style: { ...bodyStyle, fontSize: 25, bold: true, color },
        }),
        ...lines.map((line) => bullet(line, C.ink, 20)),
      ],
    ),
  );
}

function step(number, title, detail, color) {
  return row(
    { name: `step-${number}`, width: fill, height: hug, gap: 18, align: "start" },
    [
      panel(
        {
          name: `step-number-${number}`,
          width: fixed(48),
          height: fixed(48),
          fill: color,
          borderRadius: "rounded-full",
          align: "center",
          justify: "center",
        },
        text(String(number), {
          name: `step-number-text-${number}`,
          width: hug,
          height: hug,
          style: {
            fontFace: "Aptos Display",
            fontSize: 24,
            bold: true,
            color: C.white,
          },
        }),
      ),
      column(
        { name: `step-copy-${number}`, width: fill, height: hug, gap: 2 },
        [
          text(title, {
            name: `step-title-${number}`,
            width: fill,
            height: hug,
            style: { ...bodyStyle, fontSize: 24, bold: true },
          }),
          text(detail, {
            name: `step-detail-${number}`,
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 18 },
          }),
        ],
      ),
    ],
  );
}

function titleStack(kicker, title, subtitle, color = C.mango) {
  return column(
    { name: "title-stack", width: fill, height: hug, gap: 13 },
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
        style: titleStyle,
      }),
      text(subtitle, {
        name: "slide-subtitle",
        width: wrap(1320),
        height: hug,
        style: { ...smallStyle, fontSize: 22 },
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
    { frame: { left: 0, top: 0, width: W, height: H }, baseUnit: 8 },
  );
  slide.speakerNotes.setText(notes.trim());
}

await fs.mkdir(outDir, { recursive: true });
await fs.mkdir(renderDir, { recursive: true });
await fs.mkdir(assetDir, { recursive: true });

await fs.copyFile(screenshot("figure-a1-main-interface.png"), path.join(assetDir, "hm-main.png"));
await fs.copyFile(screenshot("figure-a2-chat-interaction.png"), path.join(assetDir, "hm-chat.png"));
await fs.copyFile(screenshot("figure-a5-preferences-dialog.png"), path.join(assetDir, "hm-preferences.png"));
await fs.copyFile(screenshot("figure-a4-dashboard.png"), path.join(assetDir, "hm-dashboard.png"));

const deck = Presentation.create({ slideSize: { width: W, height: H } });

addSlide(
  deck,
  grid(
    {
      name: "cover-root",
      width: fill,
      height: fill,
      columns: [fr(1), fr(0.96)],
      columnGap: 58,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "cover-copy", width: fill, height: fill, gap: 19, justify: "center" },
        [
          text("FINAL YEAR PROJECT DEMO", {
            name: "cover-kicker",
            width: fill,
            height: hug,
            style: { ...labelStyle, color: C.leaf },
          }),
          text("Expressive Conversational Avatar Interface", {
            name: "cover-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 68 },
          }),
          accentRule(C.mango, 280),
          text(
            "A web app where an AI chat reply controls text, voice, emotion labels, and a 3D avatar.",
            {
              name: "cover-summary",
              width: wrap(790),
              height: hug,
              style: { ...bodyStyle, fontSize: 28, color: C.muted },
            },
          ),
          column(
            { name: "cover-bullets", width: fill, height: hug, gap: 11 },
            [
              bullet("Problem: text-only chatbots can feel flat and less engaging.", C.ink, 20),
              bullet("Aim: make AI chat more expressive through avatar movement and voice.", C.ink, 20),
              bullet("Contribution: a practical, testable pipeline from AI output to avatar behaviour.", C.ink, 20),
            ],
          ),
        ],
      ),
      panel(
        {
          name: "cover-image",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "cover-screenshot",
          path: asset("hm-chat.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Avatar assistant chat interface",
        }),
      ),
    ],
  ),
  `
  My project is an expressive conversational avatar interface. The main problem is that text-only chatbots can give useful answers, but they often feel flat because they have no body language, voice, or visible emotional cues. My aim was to build a web app where the AI reply can also control a 3D avatar and spoken response. The main contribution is a practical pipeline that connects AI output to avatar behaviour in a way that is simple to explain and test.
  `,
);

addSlide(
  deck,
  column(
    { name: "rq-root", width: fill, height: fill, gap: 32, padding: { x: 90, y: 68 } },
    [
      titleStack(
        "AIM AND RESEARCH QUESTION",
        "Can a simple expressive avatar make AI chat feel more engaging?",
        "The report focuses on a lightweight interface, not a full digital human or true emotional intelligence.",
        C.blue,
      ),
      grid(
        {
          name: "rq-grid",
          width: fill,
          height: grow(1),
          columns: [fr(1), fr(1)],
          columnGap: 48,
          alignItems: "start",
        },
        [
          column(
            { name: "rq-left", width: fill, height: hug, gap: 20 },
            [
              infoPanel("Research question", [
                "Can a lightweight expressive avatar improve perceived engagement, naturalness, and usability?",
                "The demo should show how the avatar adds expression beyond a normal chat box.",
              ], C.plum),
              infoPanel("What I built to answer it", [
                "A chat interface connected to an AI model.",
                "A 3D avatar that reacts with states like idle, thinking, talking, happy, sad, confused, and empathetic.",
                "Voice output and settings so users can control the experience.",
              ], C.blue),
            ],
          ),
          column(
            { name: "rq-right", width: fill, height: hug, gap: 20 },
            [
              infoPanel("Why the scope is realistic", [
                "The avatar uses simple states instead of pretending to understand real emotion.",
                "Lip-sync is approximate rather than perfectly matched to every sound.",
                "The system keeps text as the main output, so it still works if voice or avatar features fail.",
              ], C.leaf),
              infoPanel("What is out of scope", [
                "Camera emotion detection.",
                "Motion capture.",
                "Real-time voice conversation.",
                "Professional counselling or mental-health support.",
              ], C.mango),
            ],
          ),
        ],
      ),
    ],
  ),
  `
  The research question is about whether a lightweight expressive avatar can improve engagement, naturalness, and usability when using an AI chatbot. I kept the scope realistic. The avatar does not truly understand emotions. It uses simple labels and states. That makes the system easier to control, easier to test, and more appropriate for a final-year project.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "artefact-root",
      width: fill,
      height: fill,
      columns: [fr(0.94), fr(1.06)],
      columnGap: 54,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "artefact-copy", width: fill, height: fill, gap: 22, justify: "center" },
        [
          text("What I created", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.leaf, 210),
          text(
            "The final project is a working full-stack web app, not only a visual demo.",
            {
              name: "artefact-claim",
              width: wrap(740),
              height: hug,
              style: { ...bodyStyle, fontSize: 27, bold: true },
            },
          ),
          column(
            { name: "artefact-list", width: fill, height: hug, gap: 12 },
            [
              bullet("Next.js, React, TypeScript, OpenAI, Three.js, React Three Fiber, and VRM models.", C.ink, 21),
              bullet("Guest access, account login, password reset, and signed sessions.", C.ink, 21),
              bullet("Saved conversations, guest-to-account migration, dashboard, and avatar selection.", C.ink, 21),
              bullet("Settings for voice, avatar visibility, reduced motion, and compact layout.", C.ink, 21),
              bullet("Fallbacks for voice failure, avatar loading issues, and storage limits.", C.ink, 21),
            ],
          ),
        ],
      ),
      panel(
        {
          name: "artefact-image",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "main-screenshot",
          path: asset("hm-main.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Main avatar assistant interface",
        }),
      ),
    ],
  ),
  `
  This slide is where I show that the project is more than an avatar animation. It is a full-stack web app with a real interface, AI chat, voice output, account features, saved conversations, settings, and fallback behaviour. These features support usability and reliability, which are important parts of the report.
  `,
);

addSlide(
  deck,
  column(
    { name: "pipeline-root", width: fill, height: fill, gap: 32, padding: { x: 90, y: 68 } },
    [
      titleStack(
        "MAIN TECHNICAL CONTRIBUTION",
        "One AI reply controls the chat, voice, and avatar",
        "Instead of returning text only, the AI response includes simple labels for emotion and avatar state.",
        C.mango,
      ),
      grid(
        {
          name: "pipeline-grid",
          width: fill,
          height: grow(1),
          columns: [fr(1), fixed(54), fr(1), fixed(54), fr(1), fixed(54), fr(1)],
          columnGap: 14,
          alignItems: "center",
        },
        [
          infoPanel("1. User message", [
            "The chat sends the conversation to /api/chat.",
            "The server checks input, session, origin, and rate limits.",
          ], C.blue),
          text(">", { name: "arrow-1", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.blue } }),
          infoPanel("2. Structured AI reply", [
            "The model returns reply text.",
            "It also returns emotion and avatarState labels.",
          ], C.mango),
          text(">", { name: "arrow-2", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.mango } }),
          infoPanel("3. Voice", [
            "The reply is sent to text-to-speech.",
            "Audio is played while the text remains visible.",
          ], C.leaf),
          text(">", { name: "arrow-3", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.leaf } }),
          infoPanel("4. Avatar", [
            "The avatar changes expression and body state.",
            "The mouth moves while the voice is playing.",
          ], C.plum),
        ],
      ),
      text("Why this matters: the avatar behaviour is controlled and testable, not random decoration.", {
        name: "pipeline-note",
        width: fill,
        height: hug,
        style: { ...smallStyle, fontSize: 23, color: C.plum },
      }),
    ],
  ),
  `
  This is the most important technical slide. A normal chatbot returns text. My system asks the model to return text plus labels, such as emotion and avatar state. The frontend uses those labels to update the avatar and voice. This is important because the avatar behaviour is controlled and testable instead of random.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "eval-root",
      width: fill,
      height: fill,
      columns: [fr(1), fr(1)],
      columnGap: 50,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "eval-left", width: fill, height: fill, gap: 22, justify: "center" },
        [
          text("Testing and evaluation evidence", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.blue, 230),
          text(
            "The evaluation is honest: it shows the system works, but it does not claim real user satisfaction.",
            {
              name: "eval-claim",
              width: wrap(790),
              height: hug,
              style: { ...bodyStyle, fontSize: 25, bold: true },
            },
          ),
          column(
            { name: "eval-list", width: fill, height: hug, gap: 12 },
            [
              bullet("Final checks passed: lint, typecheck, server/library tests, build, and Playwright E2E.", C.ink, 21),
              bullet("Tests covered sessions, authentication, rate limits, preferences, saved conversations, and migration.", C.ink, 21),
              bullet("Playwright also tested TTS failure mode, reduced motion, and avatar visibility.", C.ink, 21),
              bullet("A logout privacy issue was found during E2E testing and fixed before final evaluation.", C.ink, 21),
            ],
          ),
        ],
      ),
      column(
        { name: "eval-right", width: fill, height: fill, gap: 20, justify: "center" },
        [
          infoPanel("Evaluation methods", [
            "Requirements-based testing.",
            "Functional testing.",
            "Usability inspection.",
            "Cognitive walkthrough.",
            "Accessibility and fallback checks.",
          ], C.leaf),
          infoPanel("Strong answer in Q&A", [
            "I cannot claim the avatar definitely improved engagement.",
            "I can claim the project produced a working, tested system ready for future user evaluation.",
          ], C.plum),
        ],
      ),
    ],
  ),
  `
  This slide is useful for marks because it shows honest evaluation. The project passed linting, type checking, tests, build, and end-to-end checks. The evaluation covers many important behaviours, including authentication, persistence, preferences, and fallbacks. I should be clear that I did not prove user satisfaction with participants. What I did prove is that the system works and is ready for future participant testing.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "demo-root",
      width: fill,
      height: fill,
      columns: [fr(0.95), fr(1.05)],
      columnGap: 54,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "demo-copy", width: fill, height: fill, gap: 18, justify: "center" },
        [
          text("Live demo plan", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.leaf, 210),
          step(1, "Show the main interface", "Avatar stage, chat panel, status indicators, settings, dashboard, and sign-in.", C.mango),
          step(2, "Send a normal greeting", "Show thinking, text response, voice playback, and talking state.", C.leaf),
          step(3, "Send an empathy prompt", "Example: 'I am nervous about presenting my final year project.'", C.blue),
          step(4, "Send a celebration prompt", "Example: 'I finished my project. Can we celebrate?'", C.plum),
          step(5, "Show settings and dashboard", "Voice mute, avatar hiding, reduced motion, saved conversation, and avatar choice.", C.mango),
        ],
      ),
      panel(
        {
          name: "demo-image",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "demo-screenshot",
          path: asset("hm-chat.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Chat interaction screenshot",
        }),
      ),
    ],
  ),
  `
  For the demo, I will keep the flow simple and reliable. I will start with the main interface, then send a normal greeting, an empathy prompt, and a celebration prompt. Then I will show the settings and dashboard. This demonstrates the full path from AI reply to text, voice, avatar state, and saved user features.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "closing-root",
      width: fill,
      height: fill,
      columns: [fr(1), fr(1)],
      columnGap: 52,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "closing-left", width: fill, height: fill, gap: 21, justify: "center" },
        [
          text("Limitations and future work", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.plum, 230),
          column(
            { name: "limits-list", width: fill, height: hug, gap: 12 },
            [
              bullet("No real participant study, so I cannot claim measured engagement improvement.", C.ink, 21),
              bullet("Emotion labels are approximate and can be wrong.", C.ink, 21),
              bullet("Lip-sync is approximate, not phoneme-perfect.", C.ink, 21),
              bullet("External AI and voice APIs can add delay and reliability risk.", C.ink, 21),
              bullet("Future work: user study, better emotion confidence, better lip-sync, accessibility testing, and stronger privacy controls.", C.ink, 21),
            ],
          ),
        ],
      ),
      column(
        { name: "closing-right", width: fill, height: fill, gap: 22, justify: "center" },
        [
          infoPanel("Final takeaway", [
            "The project shows a practical way to make AI chat more expressive.",
            "The strongest part is the controlled pipeline from AI output to avatar behaviour.",
            "It is a working and tested foundation for future user evaluation.",
          ], C.leaf),
          infoPanel("Best closing sentence", [
            "This project does not claim to build a real emotional agent; it shows how a lightweight avatar interface can add useful visual and voice feedback to AI chat.",
          ], C.blue),
        ],
      ),
    ],
  ),
  `
  I will end by being honest and confident. The project does not prove that avatars improve chat for users because that needs a participant study. But it does show a working and tested architecture for adding expressive visual and voice feedback to AI chat. The strongest contribution is the controlled pipeline from AI output to avatar behaviour.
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
await fs.writeFile(path.join(scratchDir, "high-mark-layout.json"), JSON.stringify(layout, null, 2), "utf8");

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
