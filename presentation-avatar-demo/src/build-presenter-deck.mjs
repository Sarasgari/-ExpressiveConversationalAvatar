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
const renderDir = path.join(scratchDir, "presenter-renders");
const assetDir = path.join(scratchDir, "assets");
const pptxPath = path.join(outDir, "expressive-avatar-presenter-demo-easy.pptx");

const C = {
  ink: "#18211D",
  cream: "#FBF5E9",
  paper: "#FFFDF8",
  mango: "#F28C38",
  leaf: "#2F7D62",
  blue: "#2E6FBB",
  plum: "#6B4B7A",
  soft: "#E8DDCD",
  muted: "#5E6B64",
  paleBlue: "#E8F4FF",
  paleGreen: "#E7F5EE",
  white: "#FFFFFF",
};

const titleStyle = {
  fontFace: "Aptos Display",
  fontSize: 64,
  bold: true,
  color: C.ink,
  lineHeight: 1.04,
};

const h2Style = {
  fontFace: "Aptos Display",
  fontSize: 44,
  bold: true,
  color: C.ink,
  lineHeight: 1.08,
};

const bodyStyle = {
  fontFace: "Aptos",
  fontSize: 25,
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

function accentRule(color = C.mango, width = 190) {
  return rule({
    name: "accent-rule",
    width: fixed(width),
    stroke: color,
    weight: 6,
  });
}

function bullet(textValue, color = C.ink, size = 23) {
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
    { name: "title-stack", width: fill, height: hug, gap: 14 },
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
        width: wrap(1340),
        height: hug,
        style: { ...smallStyle, fontSize: 23 },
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
      padding: { x: 28, y: 24 },
    },
    column(
      { name: "info-panel-copy", width: fill, height: hug, gap: 13 },
      [
        text(title, {
          name: "info-panel-title",
          width: fill,
          height: hug,
          style: { ...bodyStyle, fontSize: 26, bold: true, color },
        }),
        ...lines.map((line) => bullet(line, C.ink, 21)),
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
          width: fixed(50),
          height: fixed(50),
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
        { name: `step-copy-${number}`, width: fill, height: hug, gap: 3 },
        [
          text(title, {
            name: `step-title-${number}`,
            width: fill,
            height: hug,
            style: { ...bodyStyle, fontSize: 25, bold: true },
          }),
          text(detail, {
            name: `step-detail-${number}`,
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 19 },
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
  path.join(assetDir, "presenter-main-interface.png"),
);
await fs.copyFile(
  screenshot("figure-a2-chat-interaction.png"),
  path.join(assetDir, "presenter-chat-interaction.png"),
);
await fs.copyFile(
  screenshot("figure-a5-preferences-dialog.png"),
  path.join(assetDir, "presenter-preferences.png"),
);
await fs.copyFile(
  screenshot("figure-a4-dashboard.png"),
  path.join(assetDir, "presenter-dashboard.png"),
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
      columns: [fr(1.0), fr(0.95)],
      columnGap: 60,
      padding: { x: 90, y: 70 },
    },
    [
      column(
        { name: "cover-copy", width: fill, height: fill, gap: 20, justify: "center" },
        [
          text("FINAL YEAR PROJECT DEMO", {
            name: "cover-kicker",
            width: fill,
            height: hug,
            style: { ...labelStyle, color: C.leaf },
          }),
          text("Expressive Conversational Avatar", {
            name: "cover-title",
            width: fill,
            height: hug,
            style: { ...titleStyle, fontSize: 70 },
          }),
          accentRule(C.mango, 270),
          text(
            "A web app where an AI chat reply also controls the avatar's emotion, voice, and movement.",
            {
              name: "cover-subtitle",
              width: wrap(810),
              height: hug,
              style: { ...bodyStyle, fontSize: 28, color: C.muted },
            },
          ),
          column(
            { name: "cover-points", width: fill, height: hug, gap: 12 },
            [
              bullet("Aim: make chatbot conversations feel more engaging and expressive.", C.ink, 21),
              bullet("Scope: simple avatar states, not real emotional understanding.", C.ink, 21),
              bullet("Demo timing: 5-minute pitch, then 5-minute live walkthrough.", C.ink, 21),
            ],
          ),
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
          path: asset("presenter-chat-interaction.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Expressive avatar chat interface",
        }),
      ),
    ],
  ),
  `
  My project is an expressive conversational avatar for AI chat. The problem I started from is that normal chatbots are useful, but they can feel flat because they only show text. My aim was to build a web app where the assistant can reply with text, speak the reply, and move a 3D avatar at the same time. I kept the scope realistic: the avatar uses simple states, and I am not claiming that it truly understands emotions.
  `,
);

addSlide(
  deck,
  column(
    { name: "problem-root", width: fill, height: fill, gap: 34, padding: { x: 90, y: 68 } },
    [
      titleStack(
        "PROBLEM AND RESEARCH QUESTION",
        "How can an AI chatbot feel more expressive without becoming too complex?",
        "The project looks at whether simple avatar behaviour can make chat feel more engaging, natural, and usable.",
        C.blue,
      ),
      grid(
        {
          name: "problem-grid",
          width: fill,
          height: grow(1),
          columns: [fr(1), fr(1)],
          columnGap: 52,
          alignItems: "start",
        },
        [
          column(
            { name: "left-copy", width: fill, height: hug, gap: 22 },
            [
              infoPanel("Why the project matters", [
                "Text-only chat can be useful, but it has no body language.",
                "Avatar movement can show status, tone, and simple emotional cues.",
                "A web app is easy to open, test, and deploy.",
              ], C.blue),
              infoPanel("Main research question", [
                "Can a simple expressive avatar make an AI chatbot feel more engaging, natural, and usable?",
              ], C.plum),
            ],
          ),
          column(
            { name: "right-copy", width: fill, height: hug, gap: 22 },
            [
              infoPanel("Deliberately in scope", [
                "AI chat, emotion labels, and 3D avatar rendering.",
                "Text-to-speech, settings, sign-in, and saved conversations.",
                "Testing, backup behaviour, and accessibility controls.",
              ], C.leaf),
              infoPanel("Deliberately out of scope", [
                "Reading emotions from a camera or face scan.",
                "Motion capture or real-time voice conversation.",
                "Perfect lip-sync or professional mental-health support.",
              ], C.mango),
            ],
          ),
        ],
      ),
    ],
  ),
  `
  My research question is about whether a simple expressive avatar can improve the experience of using an AI chatbot. I focused on something practical instead of trying to build a full digital human. I included chat, avatar rendering, voice, saved conversations, and fallback behaviour. I deliberately left out things like motion capture, camera emotion detection, and perfect lip-sync because they would make the project much bigger.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "built-root",
      width: fill,
      height: fill,
      columns: [fr(0.95), fr(1.05)],
      columnGap: 56,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "built-copy", width: fill, height: fill, gap: 24, justify: "center" },
        [
          text("What I built", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.leaf, 210),
          text(
            "The final project is a deployed Next.js web app with a 3D avatar, chat panel, voice playback, sign-in, saved conversations, dashboard, and settings.",
            {
              name: "built-summary",
              width: wrap(760),
              height: hug,
              style: { ...bodyStyle, fontSize: 27, bold: true },
            },
          ),
          column(
            { name: "built-list", width: fill, height: hug, gap: 13 },
            [
              bullet("Users can start as a guest or sign in with an account.", C.ink, 22),
              bullet("Users can choose from multiple 3D avatar models.", C.ink, 22),
              bullet("Assistant responses can be spoken aloud using text-to-speech.", C.ink, 22),
              bullet("Settings support voice mute, avatar hiding, reduced motion, and compact layout.", C.ink, 22),
              bullet("Conversation history can persist across refresh and login.", C.ink, 22),
            ],
          ),
        ],
      ),
      panel(
        {
          name: "main-image-frame",
          width: fill,
          height: fill,
          fill: C.paper,
          line: { color: C.soft, width: 2 },
          padding: 18,
        },
        image({
          name: "main-screenshot",
          path: asset("presenter-main-interface.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Main interface screenshot",
        }),
      ),
    ],
  ),
  `
  The final project is not just a single animation. It is a real web application with both front-end and back-end features. Users can chat, hear responses, choose an avatar, change settings, sign in, and keep their conversation history. This makes it closer to a real app instead of only a visual prototype.
  `,
);

addSlide(
  deck,
  column(
    { name: "architecture-root", width: fill, height: fill, gap: 34, padding: { x: 90, y: 68 } },
    [
      titleStack(
        "CORE TECHNICAL CONTRIBUTION",
        "One AI reply controls several parts of the app",
        "The key design is that the model returns normal reply text plus simple labels for emotion and avatar state.",
        C.mango,
      ),
      grid(
        {
          name: "pipeline-grid",
          width: fill,
          height: grow(1),
          columns: [fr(1), fixed(52), fr(1), fixed(52), fr(1), fixed(52), fr(1)],
          columnGap: 16,
          alignItems: "center",
        },
        [
          infoPanel("1. User message", [
            "The chat screen sends the conversation to /api/chat.",
            "The route checks the input, user/session, and rate limits.",
          ], C.blue),
          text(">", { name: "arrow-1", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.blue } }),
          infoPanel("2. LLM response", [
            "OpenAI returns text plus labels.",
            "Fields include reply, emotion, and avatarState.",
          ], C.mango),
          text(">", { name: "arrow-2", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.mango } }),
          infoPanel("3. Voice pipeline", [
            "The reply is split into chunks and sent to /api/tts.",
            "Audio plays in order while the text appears on screen.",
          ], C.leaf),
          text(">", { name: "arrow-3", width: hug, height: hug, style: { ...titleStyle, fontSize: 42, color: C.leaf } }),
          infoPanel("4. Avatar renderer", [
            "Emotion and body states update the 3D avatar.",
            "The mouth moves while the voice is playing.",
          ], C.plum),
        ],
      ),
      text("This keeps the system easy to explain: the avatar only uses known states.", {
        name: "architecture-note",
        width: fill,
        height: hug,
        style: { ...smallStyle, fontSize: 23, color: C.plum },
      }),
    ],
  ),
  `
  The main technical contribution is the response pipeline. Instead of treating the AI output as text only, the backend asks for a reply, an emotion label, and an avatar state. The frontend then uses those labels to control speech and avatar movement. This makes the system easier to control and explain because the avatar only uses a known set of states.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "expression-root",
      width: fill,
      height: fill,
      columns: [fr(1), fr(1)],
      columnGap: 56,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "expression-left", width: fill, height: fill, gap: 24 },
        [
          titleStack(
            "AVATAR, VOICE, AND EXPRESSION",
        "The avatar uses simple states instead of pretending to read minds",
        "This is a design trade-off: fewer states, but easier to test and explain.",
            C.leaf,
          ),
          infoPanel("Supported emotional states", [
            "neutral, happy, sad, anxious, angry, confused, empathetic.",
            "These are mapped to visible avatar expressions and poses.",
          ], C.leaf),
          infoPanel("Body and speech states", [
            "thinking, listening, sad pose, wave, celebration, dance.",
            "speechState becomes talking while audio is playing.",
          ], C.mango),
        ],
      ),
      column(
        { name: "expression-right", width: fill, height: fill, gap: 22, justify: "center" },
        [
          infoPanel("How voice is handled", [
            "The text-to-speech route tries ElevenLabs when it is set up.",
            "If it fails, the route can fall back to OpenAI text-to-speech.",
            "The app remains usable because text is always shown.",
          ], C.blue),
          infoPanel("Lip-sync limitation", [
            "Mouth movement is approximate, not perfectly matched to every sound.",
            "This was acceptable because the project focuses on simple browser-based expression.",
            "Future work could use more accurate speech timing.",
          ], C.plum),
        ],
      ),
    ],
  ),
  `
  The avatar supports a small set of emotional states such as happy, sad, anxious, confused, and empathetic. It also has body states like thinking, waving, celebration, and dance. Voice is handled through text-to-speech, and the avatar switches to a talking state while the voice plays. A limitation is that the lip-sync is approximate, but that matches the simple scope of the project.
  `,
);

addSlide(
  deck,
  grid(
    {
      name: "fullstack-root",
      width: fill,
      height: fill,
      columns: [fr(0.92), fr(1.08)],
      columnGap: 54,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "fullstack-copy", width: fill, height: fill, gap: 23, justify: "center" },
        [
          text("App features and backup behaviour", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.blue, 220),
          column(
            { name: "fullstack-list", width: fill, height: hug, gap: 14 },
            [
              bullet("Guest sessions and account login are protected with signed cookies.", C.ink, 22),
              bullet("The app supports registration, login, logout, and password reset.", C.ink, 22),
              bullet("Guest conversations can move into an account after sign-in.", C.ink, 22),
              bullet("The API has input checks, request IDs, rate limits, and guest limits.", C.ink, 22),
              bullet("There are fallbacks for voice failure, avatar loading issues, and storage limits.", C.ink, 22),
            ],
          ),
        ],
      ),
      grid(
        {
          name: "screens-grid",
          width: fill,
          height: fill,
          columns: [fr(1)],
          rows: [fr(1), fr(1)],
          rowGap: 18,
        },
        [
          panel(
            { name: "prefs-frame", width: fill, height: fill, fill: C.paper, padding: 14, line: { color: C.soft, width: 2 } },
            image({
              name: "prefs-image",
              path: asset("presenter-preferences.png"),
              width: fill,
              height: fill,
              fit: "contain",
              alt: "Preferences dialog",
            }),
          ),
          panel(
            { name: "dashboard-frame", width: fill, height: fill, fill: C.paper, padding: 14, line: { color: C.soft, width: 2 } },
            image({
              name: "dashboard-image",
              path: asset("presenter-dashboard.png"),
              width: fill,
              height: fill,
              fit: "contain",
              alt: "Dashboard interface",
            }),
          ),
        ],
      ),
    ],
  ),
  `
  I also built supporting app features because I wanted the project to behave like a real application. It has guest sessions, account login, password reset, saved conversations, settings, and a dashboard. Reliability was also part of the implementation: there are input checks, rate limits, and fallback options so that one failure does not break the whole experience.
  `,
);

addSlide(
  deck,
  column(
    { name: "evaluation-root", width: fill, height: fill, gap: 30, padding: { x: 90, y: 68 } },
    [
      titleStack(
        "TESTING AND EVALUATION",
        "I did not test with outside users, so I focused on proof that the app works",
        "I do not claim real user satisfaction results; the evaluation checks whether the project works as designed.",
        C.plum,
      ),
      grid(
        {
          name: "eval-grid",
          width: fill,
          height: grow(1),
          columns: [fr(1), fr(1), fr(1)],
          columnGap: 34,
          alignItems: "start",
        },
        [
          infoPanel("Automated checks", [
            "npm run lint passed.",
            "npm run typecheck passed.",
            "npm test passed with server/library checks.",
            "npm run build passed.",
            "npm run test:e2e passed.",
          ], C.blue),
          infoPanel("What the tests cover", [
            "Authentication and signed sessions.",
            "Thread persistence and migration.",
            "Preferences and reduced motion.",
            "TTS failure mode.",
            "Logout/session boundary behaviour.",
          ], C.leaf),
          infoPanel("Other evaluation methods", [
            "Checking the project requirements.",
            "Trying different emotion scenarios.",
            "Usability inspection.",
            "Step-by-step walkthrough of user tasks.",
            "Accessibility and fallback checks.",
          ], C.mango),
        ],
      ),
      text("Important honesty point: future work should test this with real users against a normal text-only chatbot.", {
        name: "future-note",
        width: fill,
        height: hug,
        style: { ...smallStyle, fontSize: 23, color: C.plum },
      }),
    ],
  ),
  `
  Because I did not test with outside users, I evaluated the project through testing and inspection. The latest checks passed linting, type checking, server and library tests, production build, and Playwright end-to-end tests. The tests cover sign-in, saved conversations, settings, voice failure mode, and session boundaries. I am careful not to claim measured user satisfaction; future work should test this against a normal text-only chatbot with real users.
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
        { name: "demo-copy", width: fill, height: fill, gap: 20, justify: "center" },
        [
          text("Live demo plan", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.leaf, 210),
          step(1, "Open the main interface", "Point out the avatar, chat panel, voice/mood/storage status, and settings.", C.mango),
          step(2, "Send a normal greeting", "Show the message, thinking state, response text, voice, and talking state.", C.leaf),
          step(3, "Send an empathy prompt", "Use a nervous-presentation prompt to show a supportive response.", C.blue),
          step(4, "Send a celebration prompt", "Show a celebration or dance-style body movement.", C.plum),
          step(5, "Show settings and dashboard", "Voice mute, avatar visibility, reduced motion, saved account data, and avatar choice.", C.mango),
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
          path: asset("presenter-chat-interaction.png"),
          width: fill,
          height: fill,
          fit: "contain",
          alt: "Chat interaction screenshot",
        }),
      ),
    ],
  ),
  `
  During the live demo, I will keep the flow simple. First I will show the main interface. Then I will send a normal message, an empathy message, and a celebration message. After that I will show the settings and the dashboard. The goal is to show the complete flow: AI reply, emotion labels, avatar state, voice, and saved-conversation features.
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
      columnGap: 58,
      padding: { x: 90, y: 68 },
    },
    [
      column(
        { name: "closing-left", width: fill, height: fill, gap: 24, justify: "center" },
        [
          text("Final takeaway", {
            name: "slide-title",
            width: fill,
            height: hug,
            style: titleStyle,
          }),
          accentRule(C.plum, 220),
          text(
            "The key contribution is the pipeline that connects an AI reply to expressive avatar behaviour.",
            {
              name: "closing-claim",
              width: wrap(820),
              height: hug,
              style: { ...h2Style, fontSize: 46, color: C.leaf },
            },
          ),
          column(
            { name: "limitations-list", width: fill, height: hug, gap: 12 },
            [
              bullet("Emotion selection is approximate and can be wrong.", C.ink, 21),
              bullet("Lip-sync is approximate rather than perfectly timed.", C.ink, 21),
              bullet("External AI and voice APIs can add delay, cost, and dependency risk.", C.ink, 21),
              bullet("The next step is testing with real users against a text-only chatbot.", C.ink, 21),
            ],
          ),
        ],
      ),
      column(
        { name: "closing-right", width: fill, height: fill, gap: 20, justify: "center" },
        [
          infoPanel("Likely Q&A answers", [
            "Why use labels? They give the frontend clear states instead of guessing from the reply text.",
            "Why simple states? They are easier to explain, test, and control.",
            "How does voice sync? The app splits text, plays audio in order, and sets the avatar to talking.",
            "What would I improve? Real user testing, better emotion confidence, better lip-sync, and faster voice playback.",
          ], C.blue),
          text("End sentence: This project shows a practical way to make an AI chatbot feel more expressive without building an overly complex digital human.", {
            name: "end-sentence",
            width: fill,
            height: hug,
            style: { ...smallStyle, fontSize: 23, color: C.plum },
          }),
        ],
      ),
    ],
  ),
  `
  My final takeaway is that the project shows a practical and explainable way to connect an AI reply to expressive avatar behaviour. I would be honest about the limitations: emotion mapping is approximate, lip-sync is approximate, and the system depends on external APIs. With more time, I would test it with real users, improve emotion confidence, and add better lip-sync.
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
  path.join(scratchDir, "presenter-layout.json"),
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
