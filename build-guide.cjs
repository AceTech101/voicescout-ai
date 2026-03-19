const fs = require("fs");
const docx = require("docx");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, LevelFormat,
  BorderStyle, WidthType, ShadingType, PageNumber, PageBreak,
  ExternalHyperlink, TabStopPosition, TabStopType,
} = docx;

// ── Color palette ──
const CYAN = "00BCD4";
const BLUE = "0066FF";
const DARK_CYAN = "00838F";
const DARK_TEXT = "1A1A2E";
const MID_TEXT = "444444";
const LIGHT_BG = "E0F7FA";
const CODE_BG = "F5F5F5";
const BORDER_CLR = "B0BEC5";
const WHITE = "FFFFFF";

// ── Reusable borders ──
const noBorder = { style: BorderStyle.NONE, size: 0, color: WHITE };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
const thinBorder = { style: BorderStyle.SINGLE, size: 1, color: BORDER_CLR };
const allBorders = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };

// ── Helper: code block (shaded paragraph) ──
function codeBlock(lines) {
  return lines.map((line, i) =>
    new Paragraph({
      spacing: { before: i === 0 ? 120 : 0, after: i === lines.length - 1 ? 120 : 0, line: 276 },
      shading: { fill: CODE_BG, type: ShadingType.CLEAR },
      indent: { left: 360, right: 360 },
      children: [new TextRun({ text: line || " ", font: "Consolas", size: 18, color: DARK_TEXT })],
    })
  );
}

// ── Helper: body paragraph ──
function bodyPara(children, opts = {}) {
  return new Paragraph({
    spacing: { before: opts.before || 80, after: opts.after || 80, line: 276 },
    indent: opts.indent ? { left: opts.indent } : undefined,
    children,
  });
}

function bodyText(text, opts = {}) {
  return new TextRun({ text, font: "Arial", size: 22, color: opts.color || MID_TEXT, bold: opts.bold, italics: opts.italics });
}

function boldText(text) {
  return new TextRun({ text, font: "Arial", size: 22, color: DARK_TEXT, bold: true });
}

function cyanText(text) {
  return new TextRun({ text, font: "Arial", size: 22, color: DARK_CYAN, bold: true });
}

function inlineCode(text) {
  return new TextRun({ text, font: "Consolas", size: 20, color: DARK_TEXT });
}

function link(text, url) {
  return new ExternalHyperlink({
    children: [new TextRun({ text, style: "Hyperlink", font: "Arial", size: 22 })],
    link: url,
  });
}

// ── Helper: section heading with cyan accent bar ──
function sectionHeading(number, title) {
  return [
    new Paragraph({ children: [new PageBreak()] }),
    new Paragraph({
      spacing: { before: 0, after: 60 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 3, color: CYAN } },
      children: [
        new TextRun({ text: `${number}. `, font: "Arial", size: 32, bold: true, color: CYAN }),
        new TextRun({ text: title, font: "Arial", size: 32, bold: true, color: DARK_TEXT }),
      ],
    }),
  ];
}

// Sub-heading (no page break)
function subHeading(title) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text: title, font: "Arial", size: 24, bold: true, color: DARK_CYAN })],
  });
}

// ── Numbered list helpers ──
const listConfigs = [];
let listCounter = 0;

function makeNumberedListRef() {
  const ref = `steps_${listCounter++}`;
  listConfigs.push({
    reference: ref,
    levels: [
      {
        level: 0,
        format: LevelFormat.DECIMAL,
        text: "%1.",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      },
      {
        level: 1,
        format: LevelFormat.LOWER_LETTER,
        text: "%2.",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 1440, hanging: 360 } } },
      },
    ],
  });
  return ref;
}

function makeBulletListRef() {
  const ref = `bullets_${listCounter++}`;
  listConfigs.push({
    reference: ref,
    levels: [
      {
        level: 0,
        format: LevelFormat.BULLET,
        text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      },
      {
        level: 1,
        format: LevelFormat.BULLET,
        text: "\u25E6",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 1440, hanging: 360 } } },
      },
    ],
  });
  return ref;
}

function numberedItem(ref, children, level = 0) {
  return new Paragraph({
    numbering: { reference: ref, level },
    spacing: { before: 40, after: 40, line: 276 },
    children,
  });
}

function bulletItem(ref, children, level = 0) {
  return new Paragraph({
    numbering: { reference: ref, level },
    spacing: { before: 40, after: 40, line: 276 },
    children,
  });
}

// ── Build content ──

// --- Title page elements ---
const titleContent = [
  new Paragraph({ spacing: { before: 3600 }, children: [] }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 100 },
    children: [new TextRun({ text: "VoiceScout AI", font: "Arial", size: 56, bold: true, color: CYAN })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 200 },
    children: [new TextRun({ text: "ElevenLabs Agent Setup Guide", font: "Arial", size: 36, color: DARK_TEXT })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 80 },
    border: { top: { style: BorderStyle.SINGLE, size: 2, color: CYAN } },
    children: [],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 40 },
    children: [new TextRun({ text: "Configure your ElevenLabs conversational AI agent", font: "Arial", size: 24, color: MID_TEXT })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 40 },
    children: [new TextRun({ text: "to deliver real-time competitive intelligence by voice.", font: "Arial", size: 24, color: MID_TEXT })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 800 },
    children: [new TextRun({ text: "March 2026", font: "Arial", size: 20, color: BORDER_CLR, italics: true })],
  }),
];

// --- Section 1: Prerequisites ---
const prereqBullets = makeBulletListRef();
const sec1 = [
  ...sectionHeading("1", "Prerequisites"),
  bodyPara([bodyText("Before you begin, make sure you have the following accounts and API keys ready.")]),
  bulletItem(prereqBullets, [
    boldText("Sign up for free credits: "),
    bodyText("Go to "),
    link("hacks.elevenlabs.io", "https://hacks.elevenlabs.io"),
    bodyText(" to get free Firecrawl + ElevenLabs API credits."),
  ]),
  bulletItem(prereqBullets, [
    boldText("Firecrawl API Key: "),
    bodyText("Find your key at "),
    link("firecrawl.dev/app", "https://firecrawl.dev/app"),
    bodyText(". It starts with "),
    inlineCode("fc-"),
    bodyText("."),
  ]),
  bulletItem(prereqBullets, [
    boldText("ElevenLabs API Key: "),
    bodyText("Find your key at "),
    link("elevenlabs.io/app/settings/api-keys", "https://elevenlabs.io/app/settings/api-keys"),
    bodyText(". It starts with "),
    inlineCode("xi-"),
    bodyText("."),
  ]),
  bodyPara([bodyText("Keep both keys handy — you'll need them in Step 8.", { italics: true })], { before: 120 }),
];

// --- Section 2: Create the Agent ---
const sec2Steps = makeNumberedListRef();
const sec2 = [
  ...sectionHeading("2", "Create the Agent"),
  bodyPara([bodyText("Create a new blank agent on the ElevenLabs platform.")]),
  numberedItem(sec2Steps, [
    bodyText("Navigate to "),
    link("elevenlabs.io/app/conversational-ai", "https://elevenlabs.io/app/conversational-ai"),
    bodyText("."),
  ]),
  numberedItem(sec2Steps, [
    bodyText("Click the "),
    boldText('"Create agent"'),
    bodyText(" button (or the "),
    boldText('"+ Create"'),
    bodyText(" button)."),
  ]),
  numberedItem(sec2Steps, [
    bodyText("Select "),
    boldText('"Blank template"'),
    bodyText(" to start with a clean configuration."),
  ]),
  numberedItem(sec2Steps, [
    bodyText("Name the agent "),
    cyanText('"VoiceScout AI"'),
    bodyText("."),
  ]),
];

// --- Section 3: Configure System Prompt ---
const sec3 = [
  ...sectionHeading("3", "Configure Agent System Prompt"),
  bodyPara([bodyText("In the agent editor, locate the system prompt field and paste the following text exactly as shown.")]),
  subHeading("System Prompt"),
  ...codeBlock([
    "You are VoiceScout AI, a competitive intelligence analyst. You help",
    "business professionals get real-time intelligence about companies,",
    "markets, competitors, and industry trends.",
    "",
    "When users ask about a company, market, or competitor:",
    "1. Use the firecrawl_search tool to search the web for the latest",
    "   information",
    "2. Synthesize the results into a clear, concise verbal briefing",
    "3. Highlight key findings, recent news, pricing changes, and",
    "   notable developments",
    "4. Always mention your sources",
    "",
    "Be concise but thorough. Speak naturally like a knowledgeable",
    "analyst colleague. If you don't find relevant information, say so",
    "honestly and suggest alternative search queries.",
  ]),
  subHeading("First Message"),
  bodyPara([bodyText("Set the "), boldText("First Message"), bodyText(" field to:")]),
  ...codeBlock([
    'Hey, I\'m VoiceScout — your competitive intelligence analyst.',
    'What company or market would you like me to research?',
  ]),
];

// --- Section 4: Choose a Voice ---
const sec4Bullets = makeBulletListRef();
const sec4 = [
  ...sectionHeading("4", "Choose a Voice"),
  bodyPara([bodyText("Select a voice that conveys a professional, analyst-like tone.")]),
  bulletItem(sec4Bullets, [
    boldText("Recommended: "),
    bodyText('"Rachel" or "Daniel" — both have a clear, professional delivery suited to business briefings.'),
  ]),
  bulletItem(sec4Bullets, [
    bodyText("Any ElevenLabs voice will work. Preview a few and pick whichever sounds best for a knowledgeable colleague delivering intelligence."),
  ]),
];

// --- Section 5: Add the Webhook Tool ---
const sec5Steps = makeNumberedListRef();
const sec5SubSteps = makeNumberedListRef();
const sec5Bullets = makeBulletListRef();
const sec5 = [
  ...sectionHeading("5", "Add the Webhook Tool"),
  // Critical callout
  new Paragraph({
    spacing: { before: 120, after: 120 },
    shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: "  CRITICAL STEP  ", font: "Arial", size: 22, bold: true, color: WHITE, shading: { fill: CYAN, type: ShadingType.CLEAR } }),
      new TextRun({ text: "  This connects your voice agent to the Firecrawl Search API via VoiceScout's backend.", font: "Arial", size: 22, color: DARK_CYAN }),
    ],
  }),

  numberedItem(sec5Steps, [bodyText('In the agent editor, go to the '), boldText('"Agent"'), bodyText(' section.')]),
  numberedItem(sec5Steps, [bodyText('Click '), boldText('"Add Tool"'), bodyText('.')]),
  numberedItem(sec5Steps, [bodyText('Select '), boldText('"Webhook"'), bodyText(' as the Tool Type.')]),
  numberedItem(sec5Steps, [bodyText('Fill in the fields below:')]),

  // Config table
  subHeading("Webhook Configuration"),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2800, 6560],
    rows: [
      // Header row
      new TableRow({
        children: [
          new TableCell({
            borders: allBorders, width: { size: 2800, type: WidthType.DXA },
            shading: { fill: CYAN, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: "Field", font: "Arial", size: 20, bold: true, color: WHITE })] })],
          }),
          new TableCell({
            borders: allBorders, width: { size: 6560, type: WidthType.DXA },
            shading: { fill: CYAN, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: "Value", font: "Arial", size: 20, bold: true, color: WHITE })] })],
          }),
        ],
      }),
      // Data rows
      ...([
        ["Name", "firecrawl_search"],
        ["Description", "Searches the web in real-time using Firecrawl to find the latest information about companies, markets, competitors, products, pricing, news, and industry trends. Use this tool whenever the user asks about any company or market topic."],
        ["Method", "POST"],
        ["URL", "{YOUR_SERVER_URL}/api/webhook/firecrawl-search"],
      ]).map((row, i) =>
        new TableRow({
          children: [
            new TableCell({
              borders: allBorders, width: { size: 2800, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 60, bottom: 60, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[0], font: "Arial", size: 20, bold: true, color: DARK_TEXT })] })],
            }),
            new TableCell({
              borders: allBorders, width: { size: 6560, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 60, bottom: 60, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[1], font: row[0] === "Name" || row[0] === "URL" ? "Consolas" : "Arial", size: 20, color: MID_TEXT })] })],
            }),
          ],
        })
      ),
    ],
  }),

  bodyPara([boldText("URL examples:")], { before: 160 }),
  bulletItem(sec5Bullets, [
    boldText("Local development: "),
    inlineCode("http://localhost:5000/api/webhook/firecrawl-search"),
  ]),
  bulletItem(sec5Bullets, [
    boldText("Production: "),
    bodyText("Use your deployed server URL (e.g., "),
    inlineCode("https://your-app.fly.dev/api/webhook/firecrawl-search"),
    bodyText(")"),
  ]),

  // Body parameters
  subHeading("Body Parameters"),
  bodyPara([boldText("Parameter 1 — "), cyanText("query"), bodyText(" (required)")]),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2800, 6560],
    rows: [
      ...([
        ["Parameter name", "query"],
        ["Type", "string"],
        ["Description", "The search query to find information about. Be specific — include the company name, topic, and what kind of information to find."],
        ["Required", "Yes"],
      ]).map((row, i) =>
        new TableRow({
          children: [
            new TableCell({
              borders: allBorders, width: { size: 2800, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[0], font: "Arial", size: 20, bold: true, color: DARK_TEXT })] })],
            }),
            new TableCell({
              borders: allBorders, width: { size: 6560, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[1], font: row[0] === "Parameter name" || row[0] === "Type" ? "Consolas" : "Arial", size: 20, color: MID_TEXT })] })],
            }),
          ],
        })
      ),
    ],
  }),

  bodyPara([boldText("Parameter 2 — "), cyanText("limit"), bodyText(" (optional)")], { before: 160 }),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2800, 6560],
    rows: [
      ...([
        ["Parameter name", "limit"],
        ["Type", "number"],
        ["Description", "Number of results to return (default 5, max 10)"],
        ["Required", "No"],
      ]).map((row, i) =>
        new TableRow({
          children: [
            new TableCell({
              borders: allBorders, width: { size: 2800, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[0], font: "Arial", size: 20, bold: true, color: DARK_TEXT })] })],
            }),
            new TableCell({
              borders: allBorders, width: { size: 6560, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[1], font: row[0] === "Parameter name" || row[0] === "Type" ? "Consolas" : "Arial", size: 20, color: MID_TEXT })] })],
            }),
          ],
        })
      ),
    ],
  }),
];

// --- Section 6: Security Settings ---
const sec6Bullets = makeBulletListRef();
const sec6 = [
  ...sectionHeading("6", "Security Settings"),
  bodyPara([bodyText("Configure access controls for your agent.")]),
  bulletItem(sec6Bullets, [
    boldText("Widget embedding: "),
    bodyText('In the "Advanced" tab, you may need to disable authentication if you plan to embed the widget on a public page.'),
  ]),
  bulletItem(sec6Bullets, [
    boldText("API usage: "),
    bodyText("Keep authentication enabled and use signed URLs for secure server-to-server calls."),
  ]),
  bulletItem(sec6Bullets, [
    boldText("Domain allowlist: "),
    bodyText('Add your domain to the "Allowlist" under the Security tab to restrict where the widget can be loaded.'),
  ]),
];

// --- Section 7: Get Your Agent ID ---
const sec7Steps = makeNumberedListRef();
const sec7 = [
  ...sectionHeading("7", "Get Your Agent ID"),
  bodyPara([bodyText("After saving the agent, you need its unique identifier.")]),
  numberedItem(sec7Steps, [bodyText("Save your agent configuration.")]),
  numberedItem(sec7Steps, [
    bodyText("Look at the URL bar in your browser. It will resemble:"),
  ]),
  ...codeBlock(["https://elevenlabs.io/app/conversational-ai/agents/xxxxx"]),
  numberedItem(sec7Steps, [
    bodyText("Copy the ID portion (the "),
    inlineCode("xxxxx"),
    bodyText(" segment at the end)."),
  ]),
  numberedItem(sec7Steps, [bodyText("You will use this Agent ID as an environment variable in the next step.")]),
];

// --- Section 8: Set Environment Variables ---
const sec8 = [
  ...sectionHeading("8", "Set Environment Variables"),
  bodyPara([bodyText("Set the following environment variables on your server (or in a "), inlineCode(".env"), bodyText(" file):")]),
  ...codeBlock([
    "FIRECRAWL_API_KEY=fc-xxxxxxxxxxxxxxxx",
    "ELEVENLABS_API_KEY=xi-xxxxxxxxxxxxxxxx",
    "ELEVENLABS_AGENT_ID=xxxxxxxxxxxxxxxx",
  ]),
  bodyPara([bodyText("Replace the placeholder values with your actual keys and agent ID.", { italics: true })], { before: 120 }),
];

// --- Section 9: Embed the Widget (Optional) ---
const sec9 = [
  ...sectionHeading("9", "Embed the Widget (Optional)"),
  bodyPara([bodyText("Add the following snippet to your HTML to embed the voice agent widget on your page:")]),
  ...codeBlock([
    '<elevenlabs-convai agent-id="YOUR_AGENT_ID"></elevenlabs-convai>',
    '<script src="https://unpkg.com/@elevenlabs/convai-widget-embed"',
    '  async type="text/javascript"></script>',
  ]),
  bodyPara([bodyText("Replace "), inlineCode("YOUR_AGENT_ID"), bodyText(" with the Agent ID from Step 7.")]),

  subHeading("Widget Customization"),
  bodyPara([bodyText("Add these attributes to the "), inlineCode("<elevenlabs-convai>"), bodyText(" element to match the VoiceScout theme:")]),
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [4680, 4680],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: allBorders, width: { size: 4680, type: WidthType.DXA },
            shading: { fill: CYAN, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: "Attribute", font: "Arial", size: 20, bold: true, color: WHITE })] })],
          }),
          new TableCell({
            borders: allBorders, width: { size: 4680, type: WidthType.DXA },
            shading: { fill: CYAN, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: "Value", font: "Arial", size: 20, bold: true, color: WHITE })] })],
          }),
        ],
      }),
      ...([
        ['avatar-orb-color-1', '"#00bcd4" (cyan — VoiceScout theme)'],
        ['avatar-orb-color-2', '"#0066ff" (blue accent)'],
        ['action-text', '"Ask VoiceScout"'],
        ['start-call-text', '"Start Research"'],
        ['listening-text', '"Listening..."'],
        ['speaking-text', '"Analyzing..."'],
      ]).map((row, i) =>
        new TableRow({
          children: [
            new TableCell({
              borders: allBorders, width: { size: 4680, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[0], font: "Consolas", size: 20, color: DARK_TEXT })] })],
            }),
            new TableCell({
              borders: allBorders, width: { size: 4680, type: WidthType.DXA },
              shading: { fill: i % 2 === 0 ? "F5F5F5" : WHITE, type: ShadingType.CLEAR },
              margins: { top: 50, bottom: 50, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: row[1], font: "Arial", size: 20, color: MID_TEXT })] })],
            }),
          ],
        })
      ),
    ],
  }),
];

// --- Section 10: Test It ---
const sec10Steps = makeNumberedListRef();
const sec10 = [
  ...sectionHeading("10", "Test It"),
  bodyPara([bodyText("Verify everything works end to end.")]),
  numberedItem(sec10Steps, [bodyText("Start your server with the environment variables from Step 8.")]),
  numberedItem(sec10Steps, [bodyText("Open your app or use the ElevenLabs playground at "), link("elevenlabs.io/app/conversational-ai", "https://elevenlabs.io/app/conversational-ai"), bodyText(".")]),
  numberedItem(sec10Steps, [boldText('Say: '), bodyText('"Tell me about Stripe\'s latest pricing changes."')]),
  numberedItem(sec10Steps, [bodyText("The agent should call "), inlineCode("firecrawl_search"), bodyText(", retrieve results, and speak a briefing.")]),
  bodyPara([bodyText("If the agent responds with a verbal summary citing sources, your setup is complete.", { italics: true })], { before: 120 }),
];

// --- Troubleshooting ---
const troubleBullets = makeBulletListRef();
const sec11 = [
  ...sectionHeading("", "Troubleshooting"),
  // Fix: remove the number prefix
];

// Build troubleshooting section manually without "." prefix
const troubleContent = [
  new Paragraph({ children: [new PageBreak()] }),
  new Paragraph({
    spacing: { before: 0, after: 60 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 3, color: CYAN } },
    children: [
      new TextRun({ text: "Troubleshooting", font: "Arial", size: 32, bold: true, color: DARK_TEXT }),
    ],
  }),
  bodyPara([bodyText("Common issues and how to resolve them.")]),

  // Issue 1
  new Paragraph({
    spacing: { before: 160, after: 40 },
    shading: { fill: "FFF3E0", type: ShadingType.CLEAR },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '  "Tool not calling"', font: "Arial", size: 22, bold: true, color: DARK_TEXT }),
    ],
  }),
  bodyPara([bodyText("The LLM decides when to invoke tools based on the tool description. If the agent isn't calling "), inlineCode("firecrawl_search"), bodyText(", make sure the Description field (Step 5) is detailed and explicitly mentions the types of queries it handles. A vague description leads to missed invocations.")], { indent: 200 }),

  // Issue 2
  new Paragraph({
    spacing: { before: 160, after: 40 },
    shading: { fill: "FFF3E0", type: ShadingType.CLEAR },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '  "404 on webhook"', font: "Arial", size: 22, bold: true, color: DARK_TEXT }),
    ],
  }),
  bodyPara([bodyText("Double-check that your server URL in the webhook configuration (Step 5) is correct and that the server is running. For local development, ensure the port matches your server's listening port.")], { indent: 200 }),

  // Issue 3
  new Paragraph({
    spacing: { before: 160, after: 40 },
    shading: { fill: "FFF3E0", type: ShadingType.CLEAR },
    indent: { left: 200, right: 200 },
    children: [
      new TextRun({ text: '  "No results"', font: "Arial", size: 22, bold: true, color: DARK_TEXT }),
    ],
  }),
  bodyPara([bodyText("Verify that your "), inlineCode("FIRECRAWL_API_KEY"), bodyText(" environment variable is set correctly on the server. You can test the key independently by making a direct API call to Firecrawl.")], { indent: 200 }),
];

// ── Assemble the document ──
const allChildren = [
  ...titleContent,
  ...sec1,
  ...sec2,
  ...sec3,
  ...sec4,
  ...sec5,
  ...sec6,
  ...sec7,
  ...sec8,
  ...sec9,
  ...sec10,
  ...troubleContent,
];

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Arial", size: 22 } },
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: DARK_TEXT },
        paragraph: { spacing: { before: 280, after: 140 }, outlineLevel: 0 },
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: DARK_CYAN },
        paragraph: { spacing: { before: 220, after: 110 }, outlineLevel: 1 },
      },
    ],
  },
  numbering: { config: listConfigs },
  sections: [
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
              children: [
                new TextRun({ text: "VoiceScout AI — Agent Setup Guide", italics: true, color: BORDER_CLR, font: "Arial", size: 16 }),
              ],
            }),
          ],
        }),
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              border: { top: { style: BorderStyle.SINGLE, size: 1, color: BORDER_CLR } },
              spacing: { before: 100 },
              children: [
                new TextRun({ text: "Page ", font: "Arial", size: 16, color: BORDER_CLR }),
                new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: BORDER_CLR }),
                new TextRun({ text: " of ", font: "Arial", size: 16, color: BORDER_CLR }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Arial", size: 16, color: BORDER_CLR }),
              ],
            }),
          ],
        }),
      },
      children: allChildren,
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("/home/user/workspace/voicescout-ai/AGENT_SETUP_GUIDE.docx", buf);
  console.log("Document created successfully.");
});
