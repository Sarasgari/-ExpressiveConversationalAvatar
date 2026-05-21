# Demo Presentation Prep

This prep is for a 10-minute assessed demo: 5 minutes pitch, 5 minutes live demo, followed by Q&A.

## One-Sentence Project Summary

I built a full-stack expressive conversational avatar web app that connects an LLM chat assistant to a 3D VRM avatar, using structured response metadata to drive emotion, body state, speech playback, and conversation persistence.

## 5-Minute Pitch Script

### 0:00-0:40 Opening

My project is an expressive conversational avatar for LLM interaction. The motivation is that most chatbot interfaces are text-heavy and can feel emotionally flat, even when the language model gives a good response. I wanted to explore whether a lightweight avatar layer could make interaction feel more engaging and natural without building a full digital-human system.

The core research question was: to what extent can a lightweight expressive avatar interface improve perceived engagement, naturalness, and usability when interacting with an LLM-based chatbot?

### 0:40-1:30 Aim and Scope

The aim was to design, implement, and evaluate a web-based avatar assistant where the LLM does not only return text. It also returns structured metadata, such as an emotion and an avatar state. That metadata is mapped to visual behaviour in the browser.

I deliberately kept the scope lightweight and explainable. The project does not claim true emotional intelligence, camera-based emotion recognition, motion capture, or phoneme-perfect lip-sync. Instead, it focuses on a controlled state-based approach that is realistic for a final-year project and easier to evaluate.

### 1:30-2:35 What I Built

The final artefact is a Next.js full-stack web application. Users can use it as a guest or sign in, chat with the assistant, choose from multiple 3D VRM avatars, hear spoken replies, and manage preferences from a dashboard.

The main system has five connected parts:

- A chat route that calls the OpenAI API and asks for a structured response.
- An avatar state layer that maps emotion and conversational cues to states such as thinking, talking, waving, celebration, dance, sad pose, or listening.
- A Three.js and React Three Fiber avatar renderer using VRM models.
- A text-to-speech pipeline using ElevenLabs where available, with OpenAI TTS fallback.
- Persistence, authentication, preferences, and dashboard features so the prototype behaves like a real web app rather than a single-screen demo.

### 2:35-3:35 Technical Contribution

The main technical contribution is the structured response pipeline. Instead of treating the LLM output as plain text, the chat endpoint normalises it into reply text, emotion, and avatar state. On the frontend, that metadata updates the avatar expression and body state, while the voice controller chunks the reply, requests audio, queues playback, reveals the transcript, and sets the avatar to a talking state during speech.

This means one assistant response can control multiple modalities: text, voice, facial expression, and body motion.

### 3:35-4:25 Reliability and Evaluation

I also focused on reliability and evaluation. The system includes guest limits, signed cookies, password hashing, origin allowlisting, rate limits, request validation, and fallback behaviour.

For evaluation, I used non-participant methods: requirements testing, scenario-based emotion testing, heuristic evaluation, accessibility and fallback inspection, and automated tests. The latest verification passed linting, type checking, server/library tests, production build, and Playwright end-to-end tests.

### 4:25-5:00 Close

Overall, the project demonstrates that a lightweight, state-based avatar interface can add expressive multimodal feedback to an LLM chatbot without requiring a heavy digital-human pipeline. The biggest limitations are that emotion classification is approximate, lip-sync is procedural rather than phoneme-accurate, and a future evaluation should include real participant testing against a text-only chatbot baseline.

## 5-Minute Demo Flow

Use the live site if stable:

https://fyp-avatar.vercel.app

Keep the app open before the demo starts. Have a backup screen recording ready.

### 0:00-0:40 Main Interface

Show the main interface.

Say:

This is the main avatar assistant interface. The important thing to notice is that the chat is not separate from the avatar stage. The avatar has visible states, and the header shows status such as avatar, voice, mood, and storage.

### 0:40-1:30 Normal Chat Interaction

Send:

```text
Hi, can you introduce yourself briefly?
```

Point out:

- The user message appears.
- The avatar moves into a response/thinking state.
- The assistant reply appears.
- Voice starts if enabled.
- The avatar switches into a talking state during playback.

### 1:30-2:20 Emotion Scenario

Send:

```text
I am nervous about presenting my final year project. Can you reassure me?
```

Point out:

- The assistant should return an empathetic/supportive reply.
- The emotion metadata maps to a softer avatar state.
- This demonstrates the project focus: emotionally expressive interaction, not just text generation.

### 2:20-3:00 Body Cue Scenario

Send one of these depending on what works best in rehearsal:

```text
I finished my project. Can we celebrate?
```

or

```text
Can you do a little dance?
```

Point out:

- Certain conversational cues trigger special body states such as celebration or dance.
- This is handled through a controlled mapping layer rather than hard-coded UI buttons.

### 3:00-3:50 Preferences and Accessibility

Open Settings.

Show:

- Voice playback toggle.
- Avatar visibility toggle.
- Reduced motion.
- Compact layout.

Say:

These controls are important because expressive avatars should not be forced on every user. The text chat remains the primary accessible output, so the system is still usable if voice is disabled, the avatar is hidden, or 3D rendering fails.

### 3:50-4:35 Dashboard and Personalisation

Open Dashboard.

Show:

- Account state if signed in.
- Avatar selection/library.
- Saved conversation/account functionality if available.

Say:

This shows that the project was implemented as a full-stack application with persistence and personalisation, not only as a front-end animation prototype.

### 4:35-5:00 Finish Strong

Return to the assistant view.

Say:

The key point is that the LLM response drives text, emotion, avatar state, and voice behaviour through one structured pipeline. That is the main contribution of the artefact.

## Best Demo Prompts

Use prompts that are reliable and easy to explain.

```text
Hi, can you introduce yourself briefly?
```

```text
I am nervous about presenting my final year project. Can you reassure me?
```

```text
I finished my project. Can we celebrate?
```

```text
Can you do a little dance?
```

```text
I am confused about how this system works. Can you explain it simply?
```

Avoid prompts that are too open-ended, controversial, very long, or likely to trigger slow responses.

## Q&A Cheat Sheet

### What is the main contribution?

The main contribution is a lightweight architecture for expressive LLM interaction. The LLM returns structured metadata as well as text, and that metadata controls a 3D avatar's emotion, body state, and speech state.

### How is this different from a normal chatbot?

A normal chatbot usually returns text only. This system connects the reply to multimodal feedback: avatar expression, body motion, voice playback, transcript reveal, preferences, and persistence.

### How are emotions detected?

The chat endpoint asks the model for a structured response containing an emotion and avatar state. The system validates and normalises this into a known set of states: neutral, happy, sad, anxious, angry, confused, and empathetic. It also uses rule-based cues for body actions such as wave, celebration, and dance.

### Why use structured metadata instead of analysing the text afterwards?

Structured metadata makes the pipeline more explicit and controllable. The frontend does not have to guess from free text; it receives known states that can be validated and mapped to avatar behaviour.

### What happens if the metadata is wrong?

That is a known limitation. The design is lightweight and approximate, not a claim of true emotional understanding. The system constrains outputs to known states, normalises them, and can fall back to safe/default behaviour. Future work could add confidence scores, rule checks, or user correction.

### How does the avatar animation work?

The avatar is rendered with Three.js, React Three Fiber, Drei, and `@pixiv/three-vrm`. The renderer loads VRM models and applies procedural animation each frame: idle movement, blinking, facial expression presets, body pose changes, and mouth movement during speech.

### Is the lip-sync accurate?

It is approximate. The project uses procedural mouth movement linked to speech playback rather than phoneme-level viseme timing. That was a deliberate scope decision because full lip-sync would require audio timing analysis or speech marks.

### How does voice work?

The TTS route validates the request and tries ElevenLabs if configured. If ElevenLabs fails or is unavailable, it falls back to OpenAI TTS. The frontend chunks the assistant response, queues audio, reveals text, and sets the avatar speech state to talking during playback.

### Why did you include authentication and persistence?

Because the goal was to build a realistic web application, not only a visual prototype. Authentication, guest sessions, saved conversations, password reset, and dashboard features make the artefact closer to a deployable system and gave more areas for testing.

### How did you evaluate it?

I used non-participant evaluation: requirements-based testing, scenario-based emotion testing, heuristic evaluation, cognitive walkthrough, accessibility and fallback checks, and automated tests. I do not claim real participant satisfaction results.

### What tests passed?

The latest verification passed linting, TypeScript type checking, server/library tests, production build, and Playwright end-to-end tests. The tests cover areas such as auth/session logic, rate limits, preferences, thread persistence, guest-to-account migration, logout boundaries, TTS failure mode, reduced motion, and avatar visibility.

### What are the main limitations?

The main limitations are approximate emotion selection, procedural rather than phoneme-accurate lip-sync, dependency on external AI/TTS APIs, browser/WebGL performance variability, and the lack of a real participant study.

### What would you improve next?

I would run a participant study comparing this interface against a text-only chatbot, add richer emotion confidence and correction mechanisms, improve lip-sync with viseme timing, add more robust production storage, and optimise latency for speech playback.

## Questions To Ask Yourself Before The Demo

- Can I explain the project in one sentence?
- Can I explain the architecture without reading code?
- Do I know which part is the academic contribution?
- Do I know which part is the technical contribution?
- Can I explain what is deliberately out of scope?
- Can I answer why the evaluation is non-participant?
- Have I rehearsed the demo prompts and timings?
- Do I have the site already open and signed in if needed?
- Do I have a backup video?

## Final Rehearsal Timing

Aim for:

- Pitch: 4 minutes 30 seconds in practice, so you have breathing room.
- Demo: 4 minutes 30 seconds in practice, so delays do not break timing.
- Final sentence: "The key contribution is the structured pipeline connecting LLM output to expressive avatar behaviour."

