# SlideNavigator AI

**Can the slides follow the speaker?** A PowerPoint add-in that listens while you present and moves to the slide you are talking about. No clicker.

[Read the project story](https://hiteshpanwar1029.github.io/projects/slidenavigator.html): why the obvious design was impossible, and four zoom ideas that failed before one worked.

## What it does

- **Follows your words.** Talk about pricing and it moves to the pricing slide.
- **Takes commands.** "Let's move on", "go back", "start over".
- **Zooms.** "Zoom in on the chart" enlarges it with a smooth PowerPoint transition.
- **Stays put when asked.** "Lock navigation" holds the slide while you answer a question.

## How it works

```mermaid
flowchart LR
    A[Your voice] --> B[Speech to text]
    B --> C{A command?}
    C -- yes --> E[Move or zoom]
    C -- no --> D[Compare with the text<br>on every slide]
    D -- clear match --> E
    E --> F[C# bridge] --> G[PowerPoint, full screen]
```

1. The browser's speech recognition turns your voice into text.
2. The add-in compares your recent words with every slide, using TF-IDF and cosine similarity.
3. It moves only after two matches in a row for the same slide, with at least four seconds between moves. Without both rules, the slides jump around.
4. A small C# program does the moving, because PowerPoint does not let a web add-in control a full-screen slideshow.

## What is in this repo

| Folder | What is in it |
|---|---|
| `addin/` | Version 1 add-in: speech, matching, commands and screens (React, TypeScript, Office.js) |
| `bridge/` | Version 1 bridge: controls PowerPoint through a local HTTP server (C#, VSTO) |
| `v2/` | Version 2, in progress: replaces the HTTP server so no network port is needed |

## Run version 1

You need Windows, desktop PowerPoint, Node.js, and Visual Studio with the Office development tools.

1. Open `bridge/SlideNavigatorBridge.csproj` in Visual Studio. Under **Properties > Signing**, create a test certificate. Then run the project, which opens PowerPoint.
2. Start the add-in:

```bash
cd addin
npm install
npm run dev      # leave this running
npm start        # in a second terminal, loads the add-in into PowerPoint
```

## Limits

- It matches words, not meaning. If you say "revenue" and the slide says "Q3 Financial Results", it will not find it. Matching by meaning is planned.
- It works in English, on Windows only.
- Speech recognition comes from the browser engine, which may send audio to its provider's servers. Do not use it for confidential talks.

## Attribution

Specified and directed by Hitesh Panwar. Built with Claude (Anthropic), using Claude Code.
