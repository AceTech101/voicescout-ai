const fs = require("fs");
const docx = require("docx");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, HeadingLevel,
  BorderStyle, WidthType, ShadingType, PageNumber, PageBreak,
  ExternalHyperlink, Tab, TabStopPosition, TabStopType,
} = docx;

// Colors
const TEAL = "01696F";
const DARK_TEXT = "28251D";
const MUTED_TEXT = "7A7974";
const LIGHT_BG = "F0F5F5";
const BORDER_COLOR = "D4D1CA";
const WHITE = "FFFFFF";

// Borders
const noBorder = { style: BorderStyle.NONE, size: 0, color: WHITE };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
const thinBorder = { style: BorderStyle.SINGLE, size: 1, color: BORDER_COLOR };
const allBorders = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };

// Helpers
function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text })],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text })],
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [new TextRun({ text })],
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 120 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: DARK_TEXT, ...opts })],
  });
}

function bodyRuns(runs) {
  return new Paragraph({
    spacing: { after: 120 },
    children: runs,
  });
}

function emptyLine() {
  return new Paragraph({ spacing: { after: 60 }, children: [] });
}

function timestampBlock(time, title, description) {
  return new Paragraph({
    spacing: { after: 100 },
    children: [
      new TextRun({ text: time, bold: true, size: 22, font: "Arial", color: TEAL }),
      new TextRun({ text: `  ${title}`, bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
      new TextRun({ text: ` — ${description}`, size: 22, font: "Arial", color: MUTED_TEXT }),
    ],
  });
}

function bulletItem(ref, text, level = 0) {
  return new Paragraph({
    numbering: { reference: ref, level },
    spacing: { after: 60 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: DARK_TEXT })],
  });
}

function bulletItemBold(ref, boldPart, normalPart, level = 0) {
  return new Paragraph({
    numbering: { reference: ref, level },
    spacing: { after: 60 },
    children: [
      new TextRun({ text: boldPart, bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
      new TextRun({ text: normalPart, size: 22, font: "Arial", color: DARK_TEXT }),
    ],
  });
}

function numberedItem(ref, text, level = 0) {
  return new Paragraph({
    numbering: { reference: ref, level },
    spacing: { after: 60 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: DARK_TEXT })],
  });
}

function codeBlock(lines) {
  return lines.map(line =>
    new Paragraph({
      spacing: { after: 0, line: 276 },
      indent: { left: 360 },
      shading: { fill: "F5F5F0", type: ShadingType.CLEAR },
      children: [new TextRun({ text: line, size: 20, font: "Consolas", color: DARK_TEXT })],
    })
  );
}

function divider() {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER_COLOR, space: 1 } },
    children: [],
  });
}

// Build document
const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: "Arial", size: 22, color: DARK_TEXT },
      },
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: TEAL },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 },
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: DARK_TEXT },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 },
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: MUTED_TEXT },
        paragraph: { spacing: { before: 220, after: 100 }, outlineLevel: 2 },
      },
    ],
  },
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "bullets2",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "bullets3",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "bullets4",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "bullets5",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "bullets6",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "steps-demo",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "arrows",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2192", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
    ],
  },
  sections: [
    // ========== TITLE PAGE ==========
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      children: [
        emptyLine(),
        emptyLine(),
        emptyLine(),
        emptyLine(),
        emptyLine(),
        emptyLine(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "VOICESCOUT AI", size: 56, bold: true, font: "Arial", color: TEAL })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 80 },
          children: [new TextRun({ text: "Competitive Intelligence, Powered by Voice", size: 28, font: "Arial", color: MUTED_TEXT, italics: true })],
        }),
        divider(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 120 },
          children: [new TextRun({ text: "Hackathon Submission Kit", size: 36, bold: true, font: "Arial", color: DARK_TEXT })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 60 },
          children: [new TextRun({ text: "ElevenHacks #1  |  $19,480 Prize Pool", size: 24, font: "Arial", color: MUTED_TEXT })],
        }),
        emptyLine(),
        emptyLine(),
        emptyLine(),
        emptyLine(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 60 },
          children: [new TextRun({ text: "Demo Video Strategy  \u00B7  Social Media Templates  \u00B7  Submission Description", size: 20, font: "Arial", color: MUTED_TEXT })],
        }),
        emptyLine(),
        emptyLine(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "March 2026", size: 22, font: "Arial", color: MUTED_TEXT })],
        }),
      ],
    },
    // ========== MAIN CONTENT ==========
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: "VoiceScout AI — Hackathon Submission Kit", italics: true, color: MUTED_TEXT, size: 16, font: "Arial" })],
            }),
          ],
        }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({ text: "Page ", size: 16, font: "Arial", color: MUTED_TEXT }),
                new TextRun({ children: [PageNumber.CURRENT], size: 16, font: "Arial", color: MUTED_TEXT }),
                new TextRun({ text: " of ", size: 16, font: "Arial", color: MUTED_TEXT }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, font: "Arial", color: MUTED_TEXT }),
              ],
            }),
          ],
        }),
      },
      children: [
        // ===== PART 1: DEMO VIDEO STRATEGY =====
        heading1("Part 1: Demo Video Strategy"),
        body("This section provides a complete strategy for producing a compelling 60\u201390 second demo video that showcases VoiceScout AI to hackathon judges."),
        emptyLine(),

        // Judge Requirements
        heading2("Key Requirements from Judges"),
        body("The judging criteria emphasize real product usage and production quality. Prioritize these requirements:"),
        emptyLine(),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [3120, 6240],
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders: allBorders,
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ children: [new TextRun({ text: "Requirement", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
                new TableCell({
                  borders: allBorders,
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ children: [new TextRun({ text: "Details", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
              ],
            }),
            ...([
              ["Duration", "60\u201390 seconds sweet spot"],
              ["Hook", "First 3\u20135 seconds must grab attention"],
              ["Resolution", "1080p minimum"],
              ["Product focus", "80% of the video must show the actual product in use"],
              ["Audio quality", "Clear, professional audio throughout"],
              ["Real usage", "Show genuine product interaction, not slides or mockups"],
            ].map(([label, detail]) =>
              new TableRow({
                children: [
                  new TableCell({
                    borders: allBorders,
                    width: { size: 3120, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 22, font: "Arial" })] })],
                  }),
                  new TableCell({
                    borders: allBorders,
                    width: { size: 6240, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ children: [new TextRun({ text: detail, size: 22, font: "Arial" })] })],
                  }),
                ],
              })
            )),
          ],
        }),

        emptyLine(),

        // Video Script
        heading2("Video Script (Beat-by-Beat)"),
        body("Follow this script precisely. Each segment is timed to hit the 90-second mark while maximizing the live demo portion."),
        emptyLine(),

        // HOOK
        heading3("[0:00\u20130:03] HOOK"),
        body("Screen recording of the app. Text overlay: \u201CWhat if you could just ASK about any competitor?\u201D"),
        bodyRuns([
          new TextRun({ text: "Voice: ", bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "A real query being spoken to VoiceScout plays immediately. The viewer hears the product before they understand what it is.", size: 22, font: "Arial", color: DARK_TEXT }),
        ]),
        emptyLine(),

        // THE PROBLEM
        heading3("[0:03\u20130:08] THE PROBLEM"),
        body("Quick montage: tabs of competitor websites, endless Google searches, scattered spreadsheets."),
        bodyRuns([
          new TextRun({ text: "Text overlay: ", bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "\u201CCompetitive intelligence is slow, manual, and scattered.\u201D", italics: true, size: 22, font: "Arial", color: DARK_TEXT }),
        ]),
        emptyLine(),

        // THE SOLUTION
        heading3("[0:08\u20130:15] THE SOLUTION"),
        body("VoiceScout AI landing page appears. Text overlay: \u201CVoiceScout AI \u2014 Competitive Intelligence, Powered by Voice.\u201D"),
        body("Brief pause on the clean dark UI with the voice orb."),
        emptyLine(),

        // LIVE DEMO
        heading3("[0:15\u20130:50] LIVE DEMO (The Core)"),
        bodyRuns([
          new TextRun({ text: "This is the most critical segment. ", bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "Screen record a real, unscripted conversation with VoiceScout:", size: 22, font: "Arial", color: DARK_TEXT }),
        ]),
        emptyLine(),
        numberedItem("steps-demo", "User clicks the voice orb"),
        numberedItem("steps-demo", 'User says: "Tell me about Stripe\'s latest pricing compared to PayPal"'),
        numberedItem("steps-demo", "Show the search happening in real-time (Live Sources panel populates)"),
        numberedItem("steps-demo", "Agent speaks back a briefing with key findings"),
        numberedItem("steps-demo", "Source cards appear on the right panel"),
        numberedItem("steps-demo", 'User follows up: "What about their enterprise features?"'),
        numberedItem("steps-demo", "New search results stream in, agent responds with updated briefing"),
        emptyLine(),

        // ARCHITECTURE FLEX
        heading3("[0:50\u20131:00] ARCHITECTURE FLEX"),
        body("Quick overlay showing the technical stack:"),
        bulletItemBold("bullets", "Firecrawl Search API ", "\u2192 Real-time web data"),
        bulletItemBold("bullets", "ElevenLabs Conversational AI ", "\u2192 Natural voice interaction"),
        body("Briefly show the webhook flow connecting the voice agent to Firecrawl for live search during conversation."),
        emptyLine(),

        // USE CASES
        heading3("[1:00\u20131:15] USE CASES"),
        body("Quick text cards, one per beat:"),
        bulletItem("bullets2", "Sales teams preparing for calls"),
        bulletItem("bullets2", "Founders tracking competitors"),
        bulletItem("bullets2", "Analysts monitoring markets"),
        bulletItem("bullets2", "Due diligence in seconds"),
        emptyLine(),

        // CTA
        heading3("[1:15\u20131:25] CALL TO ACTION"),
        body("Back to the app. Text overlay:"),
        new Paragraph({
          spacing: { after: 120 },
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "\u201CVoiceScout AI \u2014 Ask anything about any company. Get answers in seconds, not hours.\u201D", bold: true, italics: true, size: 24, font: "Arial", color: TEAL })],
        }),
        body("Show the project URL prominently."),
        emptyLine(),

        // CREDITS
        heading3("[1:25\u20131:30] CREDITS"),
        body("Built with Firecrawl + ElevenLabs  |  #ElevenHacks"),
        emptyLine(),

        divider(),

        // Recording Tips
        heading2("Recording Tips"),
        body("Follow these guidelines to ensure a polished, professional recording:"),
        emptyLine(),
        bulletItemBold("bullets3", "Recording tool: ", "Use OBS Studio or Loom for screen recording"),
        bulletItemBold("bullets3", "Resolution: ", "Record at 1080p or higher (4K preferred if your machine handles it)"),
        bulletItemBold("bullets3", "Audio environment: ", "Use a quiet room for the voice demo \u2014 real audio quality matters to judges"),
        bulletItemBold("bullets3", "Dark mode: ", "Keep the dark UI active \u2014 it looks more premium on video"),
        bulletItemBold("bullets3", "Mouse movements: ", "Keep movements deliberate and slow; avoid erratic cursor behavior"),
        bulletItemBold("bullets3", "API keys: ", "Pre-configure with real API keys so results are genuine, not mocked"),
        bulletItemBold("bullets3", "Backup queries: ", "Have 2\u20133 backup queries ready in case one returns poor results"),
        emptyLine(),

        heading3("Recommended Demo Queries"),
        body("These queries reliably produce rich, compelling results:"),
        bulletItem("bullets4", "\u201CStripe vs PayPal pricing\u201D"),
        bulletItem("bullets4", "\u201CLatest AI startup funding rounds\u201D"),
        bulletItem("bullets4", "\u201CNotion competitor analysis\u201D"),
        emptyLine(),

        divider(),

        // Cover Image Guidance
        heading2("Cover Image Guidance"),
        body("The cover image appears as the video thumbnail and in social embeds. Make it count."),
        emptyLine(),
        bulletItemBold("bullets5", "Option A: ", "Clean screenshot of the app in dark mode with search results visible"),
        bulletItemBold("bullets5", "Option B: ", "Stylized graphic with the VoiceScout logo, voice orb, and tagline"),
        emptyLine(),
        body("Requirements:"),
        bulletItem("bullets6", "Bold, readable at thumbnail size"),
        bulletItem("bullets6", "1200\u00D7630px recommended for social/embed compatibility"),
        bulletItem("bullets6", "Include the tagline: \u201CCompetitive Intelligence, Powered by Voice\u201D"),

        // ===== PAGE BREAK =====
        new Paragraph({ children: [new PageBreak()] }),

        // ===== PART 2: SOCIAL MEDIA TEMPLATES =====
        heading1("Part 2: Social Media Post Templates"),
        body("Each social media post earns +50 hackathon points (maximum +200 across 4 platforms). All posts must tag @elevenlabsio and use #ElevenHacks."),
        body("All templates below are copy-paste ready. Customize the video attachment for each platform."),
        emptyLine(),

        // ---- X (TWITTER) ----
        heading2("X (Twitter) Post"),
        body("Attach a 30\u201360 second native video clip. Keep the copy punchy \u2014 Twitter rewards concision."),
        emptyLine(),
        ...codeBlock([
          'What if you could just *ask* about any competitor and get a',
          'real-time briefing?',
          '',
          'I built VoiceScout AI for #ElevenHacks \u2014 a voice-powered',
          'competitive intelligence assistant.',
          '',
          '\uD83C\uDF99\uFE0F Ask about any company',
          '\uD83D\uDD0D Firecrawl searches the web live',
          '\uD83D\uDDE3\uFE0F ElevenLabs agent speaks the briefing',
          '',
          '@elevenlabsio @fiaborig',
          '',
          '[attach 30\u201360s native video clip]',
        ]),
        emptyLine(),

        divider(),

        // ---- LINKEDIN ----
        heading2("LinkedIn Post"),
        body("Attach the full demo video. LinkedIn favors native video uploads and longer-form storytelling."),
        emptyLine(),
        ...codeBlock([
          'I just built something I wish existed years ago.',
          '',
          'As a founder, I used to spend hours every week manually',
          'researching competitors \u2014 copy-pasting from websites, scanning',
          'news, building messy spreadsheets.',
          '',
          'So I built VoiceScout AI: a voice-powered competitive',
          'intelligence assistant for the #ElevenHacks hackathon.',
          '',
          'How it works:',
          '\u2192 You speak a question about any company or market',
          '\u2192 Firecrawl Search API fetches real-time web data',
          '\u2192 ElevenLabs Conversational AI synthesizes it into a spoken',
          '  briefing',
          '\u2192 You get competitor insights in seconds, not hours',
          '',
          'Built with @ElevenLabs + Firecrawl. The future of business',
          'intelligence is conversational.',
          '',
          '#ElevenHacks #AI #CompetitiveIntelligence #VoiceAI',
          '',
          '[attach demo video]',
        ]),
        emptyLine(),

        divider(),

        // ---- INSTAGRAM REELS ----
        heading2("Instagram Reels"),
        emptyLine(),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [3120, 6240],
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders: allBorders,
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ children: [new TextRun({ text: "Spec", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
                new TableCell({
                  borders: allBorders,
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ children: [new TextRun({ text: "Value", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
              ],
            }),
            ...([
              ["Format", "9:16 vertical (1080\u00D71920)"],
              ["Length", "30\u201360 seconds"],
              ["Captions", "Must be burned in (viewers watch with sound off)"],
            ].map(([label, detail]) =>
              new TableRow({
                children: [
                  new TableCell({
                    borders: allBorders,
                    width: { size: 3120, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 22, font: "Arial" })] })],
                  }),
                  new TableCell({
                    borders: allBorders,
                    width: { size: 6240, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ children: [new TextRun({ text: detail, size: 22, font: "Arial" })] })],
                  }),
                ],
              })
            )),
          ],
        }),

        emptyLine(),
        heading3("Vertical Video Script"),
        timestampBlock("[0:00\u20130:03]", "Hook", "\u201CWhat if competitor research took 10 seconds?\u201D (text on screen)"),
        timestampBlock("[0:03\u20130:08]", "UI Reveal", "Phone/screen showing VoiceScout UI"),
        timestampBlock("[0:08\u20130:25]", "Live Demo", "Ask \u201CTell me about Notion\u2019s competitors\u201D \u2014 show results populating"),
        timestampBlock("[0:25\u20130:30]", "Credits", "\u201CBuilt with Firecrawl + ElevenLabs\u201D text card"),
        emptyLine(),

        heading3("Caption (Copy-Paste Ready)"),
        ...codeBlock([
          'Voice-powered competitive intelligence \uD83C\uDF99\uFE0F Built VoiceScout AI',
          'for #ElevenHacks \u2014 just ask about any company and get a',
          'real-time briefing. @elevenlabs #ElevenHacks #AI #startup',
          '#voiceai',
        ]),
        emptyLine(),

        divider(),

        // ---- TIKTOK ----
        heading2("TikTok Post"),
        body("Use the same vertical video as Instagram Reels. Optionally add trending audio or keep the original voice."),
        emptyLine(),
        heading3("Caption (Copy-Paste Ready)"),
        ...codeBlock([
          'built a voice AI that researches any company for you in',
          'real-time \uD83E\uDD2F just ask and it searches the entire web and tells',
          'you what it found #ElevenHacks #AI #startup #voiceai',
          '#competitiveintel @elevenlabs',
        ]),
        emptyLine(),

        divider(),

        // ===== SUBMISSION DESCRIPTION =====
        heading1("Hackathon Submission Description"),
        body("Use this description in the hackathon submission form. It covers the product summary, technical approach, and target audience."),
        emptyLine(),

        heading3("Title"),
        body("VoiceScout AI \u2014 Competitive Intelligence, Powered by Voice"),
        emptyLine(),

        heading3("Description (Copy-Paste Ready)"),
        ...codeBlock([
          'VoiceScout AI is a real-time voice-powered competitive intelligence',
          'assistant. Instead of manually searching websites and compiling',
          'spreadsheets, business professionals can simply ask VoiceScout about',
          'any company, market, or competitor and receive an instant spoken',
          'briefing backed by live web data.',
          '',
          'How it works:',
          '\u2022 Firecrawl Search API powers real-time web search across multiple',
          '  sources',
          '\u2022 ElevenLabs Conversational AI provides natural voice interaction',
          '\u2022 A webhook connects the voice agent to Firecrawl, enabling live',
          '  search during conversation',
          '\u2022 Results are displayed visually with source cards while the agent',
          '  speaks',
          '',
          'Built for sales teams, founders, analysts, and anyone who needs',
          'competitive intelligence fast.',
          '',
          'Tech: Express + React + Tailwind + Firecrawl Search API + ElevenLabs',
          'Agents SDK',
        ]),
        emptyLine(),
        emptyLine(),

        // Quick Reference
        divider(),
        heading2("Quick Reference: Points Checklist"),
        emptyLine(),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [5200, 2080, 2080],
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  borders: allBorders,
                  width: { size: 5200, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ children: [new TextRun({ text: "Action", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
                new TableCell({
                  borders: allBorders,
                  width: { size: 2080, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Points", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
                new TableCell({
                  borders: allBorders,
                  width: { size: 2080, type: WidthType.DXA },
                  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
                  margins: { top: 60, bottom: 60, left: 120, right: 120 },
                  children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Status", bold: true, size: 22, font: "Arial", color: TEAL })] })],
                }),
              ],
            }),
            ...([
              ["Post on X (Twitter)", "+50", "\u2610"],
              ["Post on LinkedIn", "+50", "\u2610"],
              ["Post on Instagram Reels", "+50", "\u2610"],
              ["Post on TikTok", "+50", "\u2610"],
              ["Submit demo video", "Required", "\u2610"],
              ["Submit project description", "Required", "\u2610"],
            ].map(([action, points, status]) =>
              new TableRow({
                children: [
                  new TableCell({
                    borders: allBorders,
                    width: { size: 5200, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ children: [new TextRun({ text: action, size: 22, font: "Arial" })] })],
                  }),
                  new TableCell({
                    borders: allBorders,
                    width: { size: 2080, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: points, bold: true, size: 22, font: "Arial", color: TEAL })] })],
                  }),
                  new TableCell({
                    borders: allBorders,
                    width: { size: 2080, type: WidthType.DXA },
                    margins: { top: 60, bottom: 60, left: 120, right: 120 },
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: status, size: 28, font: "Arial" })] })],
                  }),
                ],
              })
            )),
          ],
        }),

        emptyLine(),
        bodyRuns([
          new TextRun({ text: "Maximum social media bonus: ", bold: true, size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "+200 points across 4 platforms. All posts must tag ", size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "@elevenlabsio", bold: true, size: 22, font: "Arial", color: TEAL }),
          new TextRun({ text: " and use ", size: 22, font: "Arial", color: DARK_TEXT }),
          new TextRun({ text: "#ElevenHacks", bold: true, size: 22, font: "Arial", color: TEAL }),
          new TextRun({ text: ".", size: 22, font: "Arial", color: DARK_TEXT }),
        ]),
      ],
    },
  ],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/home/user/workspace/voicescout-ai/SUBMISSION_KIT.docx", buf);
  console.log("SUBMISSION_KIT.docx created successfully!");
});
