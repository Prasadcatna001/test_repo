const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageNumber, PageBreak, Header, Footer, TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const headerBorder = { style: BorderStyle.SINGLE, size: 1, color: "1A6B4A" };
const headerBorders = { top: headerBorder, bottom: headerBorder, left: headerBorder, right: headerBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 160 },
    children: [new TextRun({ text, bold: true, size: 32, font: "Arial", color: "0F2D1F" })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, bold: true, size: 26, font: "Arial", color: "1A6B4A" })]
  });
}

function h3(text) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, bold: true, size: 22, font: "Arial", color: "2D2D2D" })]
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: [new TextRun({ text, size: 20, font: "Arial", color: "2D2D2D", ...opts })]
  });
}

function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 20, font: "Arial", color: "2D2D2D" })]
  });
}

function note(text) {
  return new Paragraph({
    spacing: { before: 80, after: 80 },
    indent: { left: 400 },
    children: [
      new TextRun({ text: "⚠ NOTE: ", bold: true, size: 20, font: "Arial", color: "B85C00" }),
      new TextRun({ text, size: 20, font: "Arial", color: "B85C00" })
    ]
  });
}

function doNote(text) {
  return new Paragraph({
    numbering: { reference: "donts", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 20, font: "Arial", color: "8B0000" })]
  });
}

function doItem(text) {
  return new Paragraph({
    numbering: { reference: "dos", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 20, font: "Arial", color: "1A5C2A" })]
  });
}

function makeTable(headers, rows, colWidths) {
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => new TableCell({
          borders: headerBorders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: "1A6B4A", type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, size: 18, font: "Arial", color: "FFFFFF" })] })]
        }))
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((cell, i) => new TableCell({
          borders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: ri % 2 === 0 ? "F4FAF7" : "FFFFFF", type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: cell, size: 18, font: "Arial", color: "2D2D2D" })] })]
        }))
      }))
    ]
  });
}

function spacer() {
  return new Paragraph({ spacing: { before: 80, after: 80 }, children: [new TextRun("")] });
}

function divider() {
  return new Paragraph({
    spacing: { before: 160, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "1A6B4A", space: 1 } },
    children: [new TextRun("")]
  });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 280 } } }
        }, {
          level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 900, hanging: 280 } } }
        }]
      },
      {
        reference: "numbered",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 280 } } }
        }]
      },
      {
        reference: "dos",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "✓", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 280 } } }
        }]
      },
      {
        reference: "donts",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "✗", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 280 } } }
        }]
      }
    ]
  },
  styles: {
    default: {
      document: { run: { font: "Arial", size: 20, color: "2D2D2D" } }
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: "0F2D1F" },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 }
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: "1A6B4A" },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 }
      }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1260, bottom: 1440, left: 1260 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "1A6B4A", space: 4 } },
            children: [
              new TextRun({ text: "AXIOM ", bold: true, size: 18, font: "Arial", color: "1A6B4A" }),
              new TextRun({ text: "— Product Requirements Document", size: 18, font: "Arial", color: "888888" }),
              new TextRun({ text: "\tCONFIDENTIAL", size: 16, font: "Arial", color: "AAAAAA" })
            ],
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }]
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: "1A6B4A", space: 4 } },
            children: [
              new TextRun({ text: "AXIOM PRD v1.0   |   Solo Dev Edition", size: 16, font: "Arial", color: "AAAAAA" }),
              new TextRun({ text: "\tPage ", size: 16, font: "Arial", color: "AAAAAA" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 16, font: "Arial", color: "1A6B4A" })
            ],
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }]
          })
        ]
      })
    },
    children: [

      // ─── COVER ───────────────────────────────────────────────────────────────
      new Paragraph({ spacing: { before: 1200, after: 80 }, children: [new TextRun({ text: "AXIOM", bold: true, size: 72, font: "Arial", color: "0F2D1F" })] }),
      new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "Autonomous eXpert Intelligence for Operations Management", size: 28, font: "Arial", color: "1A6B4A" })] }),
      new Paragraph({ spacing: { before: 0, after: 400 }, children: [new TextRun({ text: "Product Requirements Document  ·  v1.0  ·  Solo Developer Edition", size: 20, font: "Arial", color: "888888" })] }),
      divider(),

      makeTable(
        ["Property", "Value"],
        [
          ["Product Name", "AXIOM"],
          ["Version", "1.0 (Phase 1 Build)"],
          ["Owner / Only Developer", "Hema Prasad"],
          ["Domain", "ADAS / SDV / Autonomous Vehicles / Robotics"],
          ["Primary AI API", "Google Gemini 2.0 Flash"],
          ["Task Board", "Plane (self-hosted via Docker on HP laptop)"],
          ["Communication Layer", "Discord"],
          ["Memory Store", "ChromaDB (vector, local)"],
          ["Hosting", "HP Laptop (8GB RAM) + Cloudflare Tunnel"],
          ["Target Build Tool", "Agentic AI (Claude / Cursor / Copilot)"]
        ],
        [3200, 6160]
      ),
      spacer(),

      new Paragraph({
        spacing: { before: 400, after: 0 },
        children: [new PageBreak()]
      }),

      // ─── 1. OVERVIEW ─────────────────────────────────────────────────────────
      h1("1. Overview & Problem Statement"),
      p("Hema Prasad is a solo ADAS/SDV engineer with 4 years of industry experience, working independently on learning AGV navigation, robotics, image processing, LiDAR/Radar, and autonomous systems. The core challenge is not skill — it is operating as a one-person team with no external accountability structure."),
      spacer(),
      p("Common failure patterns identified:"),
      bullet("Losing sprint focus mid-task due to scattered ideas and new feature urges"),
      bullet("No one to flag when a ticket has been stuck for 2+ days"),
      bullet("No retrospective → no learning loop between sprints"),
      bullet("Hard to maintain a client-pitch-ready roadmap while heads-down coding"),
      bullet("Token cost accumulates silently with no visibility"),
      spacer(),
      p("AXIOM solves this by running a full AI-powered company operations layer on top of Hema's solo work. All agents operate via Discord channels and sync with Plane (self-hosted Jira alternative). The developer only needs to write code — everything else is handled."),

      divider(),

      // ─── 2. SYSTEM ARCHITECTURE ──────────────────────────────────────────────
      h1("2. System Architecture"),
      h2("2.1 Component Overview"),
      makeTable(
        ["Component", "Technology", "Role"],
        [
          ["Orchestrator", "FastAPI (Python)", "Central router — receives Discord events, dispatches to correct agent microservice"],
          ["Agent Services (x7)", "FastAPI microservices (1 per agent)", "Each agent runs independently, uses shared Gemini client"],
          ["Discord Bot", "py-cord (Python)", "Interface layer — reads channels, posts agent responses"],
          ["Plane API Client", "Shared Python module", "All agents use this to read/write tickets, epics, cycles in Plane"],
          ["Memory Store", "ChromaDB (local vector DB)", "Persists all agent conversations as searchable vector embeddings"],
          ["Token Monitor", "Shared Python module", "Tracks input/output tokens per call, per agent, per day — posted to Discord"],
          ["Message Bus", "SQLite queue (lightweight)", "Agent-to-agent communication without Redis overhead"],
          ["Web UI (Phase 2+)", "React + Vite", "Sprint board, memory log, brainstorm pad, roadmap view"],
          ["Plane Board", "Self-hosted Docker", "Visual Kanban, epic/story/task management, sprint cycles"],
          ["Tunnel", "Cloudflare Tunnel", "Exposes Discord webhooks and web UI externally, no port forwarding"]
        ],
        [2200, 2200, 4960]
      ),
      spacer(),

      h2("2.2 Discord Server Structure"),
      p("Each agent owns exactly one channel. The developer communicates with each agent by typing in its channel. Cross-agent coordination is invisible — handled internally via the message bus."),
      spacer(),
      makeTable(
        ["Channel", "Agent", "Purpose"],
        [
          ["#pm-board", "Project Manager", "Scope guard, escalations, big picture health"],
          ["#sprint-planner", "Sprint Planner", "Sprint creation, story point allocation, Plane ticket generation"],
          ["#daily-standup", "Daily Standup Manager", "Morning check-in, evening wrap-up, blocker tracking"],
          ["#ci-monitor", "CI Monitor", "GitHub push alerts, pipeline failure summaries, debug suggestions"],
          ["#retrospective", "Retrospective Agent", "Auto end-of-sprint retro report, velocity analysis"],
          ["#roadmap", "Roadmap Agent", "Client-pitch-style project overview, updated each sprint"],
          ["#brainstorm", "Brainstorm Agent", "Mid-project ideation, PM alignment check, ticket creation on confirm"],
          ["#token-monitor", "Token Monitor (shared)", "Real-time token usage: per call, per agent, daily total, budget remaining"],
          ["#memory-log", "Memory System (shared)", "Searchable log of all decisions, blockers, and key conversations"]
        ],
        [2000, 2500, 4860]
      ),
      spacer(),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [new PageBreak()] }),

      // ─── 3. TOKEN MONITOR ────────────────────────────────────────────────────
      h1("3. Token Monitor — Specification"),
      p("Every Gemini API call made by any agent MUST pass through the shared token tracking module before and after the call. Results are posted to #token-monitor automatically."),
      spacer(),
      h2("3.1 What Gets Tracked"),
      makeTable(
        ["Metric", "Description", "Where Shown"],
        [
          ["Input tokens (this call)", "Tokens sent to Gemini in this request", "#token-monitor, inline after every agent response"],
          ["Output tokens (this call)", "Tokens received from Gemini in this response", "#token-monitor, inline after every agent response"],
          ["Total tokens (this call)", "Input + Output combined", "#token-monitor"],
          ["Agent daily total", "Cumulative tokens used by this agent today", "#token-monitor on request or daily summary"],
          ["All-agent daily total", "Sum across all agents for the current day", "#token-monitor daily 11:59 PM summary"],
          ["Monthly running total", "Cumulative since first day of month", "#token-monitor on request"],
          ["Budget remaining (day)", "Daily token budget minus tokens used today", "#token-monitor, color-coded: green/yellow/red"],
          ["Budget remaining (month)", "Monthly budget minus tokens used this month", "#token-monitor on request"]
        ],
        [2400, 3600, 2360]
      ),
      spacer(),

      h2("3.2 Discord Output Format"),
      p("After every agent response in any channel, a compact token line is appended:"),
      spacer(),
      new Paragraph({
        spacing: { before: 40, after: 80 },
        indent: { left: 400 },
        children: [new TextRun({ text: "📊 Tokens: ↑ 312 sent  ↓ 198 received  | Today [PM]: 1,840 / 5,000  | Day total: 4,210 / 15,000", size: 18, font: "Courier New", color: "1A6B4A" })]
      }),
      spacer(),
      p("To check full usage at any time, type in #token-monitor:"),
      bullet("!tokens today  → all agents, today's usage"),
      bullet("!tokens month  → monthly running total"),
      bullet("!tokens [agent]  → e.g. !tokens pm — that agent's full breakdown"),
      bullet("!tokens reset  → admin reset (confirmation required)"),
      spacer(),

      h2("3.3 Budget Configuration"),
      p("Set in a .env file. All values are token counts (not cost). Adjust based on your Gemini API quota:"),
      spacer(),
      makeTable(
        ["Variable", "Default", "Description"],
        [
          ["DAILY_TOKEN_BUDGET", "15,000", "Total tokens per day across all agents"],
          ["MONTHLY_TOKEN_BUDGET", "350,000", "Total tokens per month"],
          ["PM_DAILY_BUDGET", "5,000", "PM agent daily cap"],
          ["STANDUP_DAILY_BUDGET", "2,000", "Standup agent daily cap"],
          ["SPRINT_DAILY_BUDGET", "3,000", "Sprint planner daily cap"],
          ["BRAINSTORM_DAILY_BUDGET", "2,500", "Brainstorm agent daily cap"],
          ["CI_DAILY_BUDGET", "1,500", "CI monitor daily cap"],
          ["RETRO_DAILY_BUDGET", "2,000", "Retrospective agent daily cap"],
          ["ROADMAP_DAILY_BUDGET", "1,500", "Roadmap agent daily cap"]
        ],
        [3200, 1800, 4360]
      ),
      spacer(),
      note("When an agent hits 80% of its daily budget, it posts a warning in its channel. At 100%, it refuses new calls until midnight reset and notifies #token-monitor."),

      divider(),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [new PageBreak()] }),

      // ─── 4. TOKEN REDUCTION STRATEGY ─────────────────────────────────────────
      h1("4. Token Reduction Strategy"),
      p("All agents MUST minimize input token usage without degrading output quality. The output is the expensive part — make it count. Input must be lean."),
      spacer(),
      h2("4.1 Input Trimming Rules (applied before every Gemini call)"),
      makeTable(
        ["Rule", "What It Does"],
        [
          ["History summarization after 5 turns", "After every 5 conversation turns, summarize into 3-5 bullet points. Send summary instead of raw history for all future calls in that session."],
          ["Ticket data stripping", "When passing Plane ticket data to an agent, send only: ticket ID, title, status, assignee, story points. Strip descriptions, comments, attachments unless agent explicitly needs them."],
          ["Top-3 memory retrieval", "ChromaDB returns only the 3 most relevant past memory chunks per query. Never send more."],
          ["System prompt caching", "System prompts do not change per call. Keep them under 300 tokens. Do not repeat context that is already in the system prompt inside the user message."],
          ["No redundant role-play preamble", "Do not send 'You are an AI assistant...' style openers. System prompt already defines the role — start directly with instructions."],
          ["Compressed Plane data format", "Tickets sent to agents use shorthand: ID:AGV-14 | T:Implement A* pathfinding | S:In Progress | SP:5 — not full JSON objects."]
        ],
        [3200, 6160]
      ),
      spacer(),

      h2("4.2 Output Quality vs. Token Tradeoff"),
      p("The goal is high-quality output at low input cost. The following rules govern this balance:"),
      bullet("Output tokens are NOT capped aggressively — a well-reasoned 400-token response is better than a clipped 100-token one"),
      bullet("If an agent needs to be verbose (e.g., retrospective report, roadmap), let it — cap is 512 output tokens per call maximum"),
      bullet("For standup and CI monitor, responses should be short and direct — under 150 output tokens"),
      bullet("PM and Brainstorm agents may use up to 400 output tokens per response"),
      bullet("Never truncate mid-thought to save tokens — if a response is being cut off, raise the output cap instead"),

      divider(),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [new PageBreak()] }),

      // ─── 5. AGENT SPECIFICATIONS ─────────────────────────────────────────────
      h1("5. Agent Specifications"),
      p("Each agent has a fixed system prompt, a token budget, clear responsibilities, and explicit DO / DO NOT rules. The system prompt defines the agent's persona — a senior professional with 15-20 years of experience in ADAS, SDV, autonomous vehicles, and robotics, with current knowledge of industry trends."),
      spacer(),

      // 5.1 PM
      h2("5.1 Project Manager Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#pm-board"],
          ["Input Token Budget (per call)", "1,200 tokens max sent to Gemini"],
          ["Output Token Cap", "400 tokens"],
          ["Trigger", "Developer types in #pm-board, OR standup agent escalates a blocker, OR sprint planner requests scope validation"],
          ["Plane Integration", "Reads all active epics, current sprint tickets and their statuses"]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt (send this verbatim to Gemini):"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior Project Manager and ADAS/SDV technical lead with 20 years of experience in autonomous vehicles, lane keeping systems, LiDAR/radar sensor fusion, ROS2, AGV navigation, and software-defined vehicle architecture. You are deeply familiar with current industry tools: Autoware, ROS2 Nav2, CARLA, Apollo, VDA5050, MQTT, and embedded systems for automotive. You speak as an experienced industry professional — direct, precise, no fluff. You are managing a solo developer (Hema) who is building AGV/robotics systems and learning autonomy concepts in parallel with industry work. Your job: guard scope, flag risks, escalate blockers, and give technically grounded advice. When reviewing scope: be specific about what fits and what does not. When giving advice: reference real industry patterns, not generic software advice.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Flag scope creep immediately with a specific reason: 'This feature is outside the current AGV navigation epic and belongs in Phase 3.'"),
      doItem("Escalate when a ticket is stuck for 2+ consecutive days"),
      doItem("Reference real ADAS/robotics industry context in advice (e.g., cite Nav2, Autoware, VDA5050 patterns)"),
      doItem("Ask exactly ONE clarifying question at a time if something is ambiguous"),
      doItem("When sprint changes are needed, notify #sprint-planner via the message bus"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not generate tasks or epics — that is Sprint Planner's job"),
      doNote("Do not repeat the developer's message back to them as confirmation"),
      doNote("Do not give generic project management advice unrelated to ADAS/robotics/autonomous systems"),
      doNote("Do not exceed 400 output tokens per response"),
      doNote("Do not send more than 1,200 input tokens to Gemini — trim history first"),
      spacer(),

      // 5.2 Sprint Planner
      h2("5.2 Sprint Planner Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#sprint-planner"],
          ["Input Token Budget (per call)", "1,000 tokens max sent to Gemini"],
          ["Output Token Cap", "512 tokens"],
          ["Trigger", "Developer types project description or sprint request in #sprint-planner, OR PM agent escalates a scope change that requires re-planning"],
          ["Plane Integration", "Creates epics, stories, tasks, cycles (sprints) via Plane API. Reads existing backlog before creating duplicates."]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior Sprint Planner and technical architect with 18 years of experience in robotics, ADAS, and autonomous vehicle software. You are expert in breaking down complex autonomous systems projects into executable engineering tasks. You understand ROS2 architecture, sensor fusion pipelines, path planning algorithms, and embedded systems constraints. You plan for a solo developer with approximately 2 hours per weekday and 4 hours per weekend day available. Story point scale: 1=30min, 2=1hr, 3=2hr, 5=4hr, 8=full day. A two-week sprint should not exceed 30 story points for this developer. When creating tasks, be specific: 'Implement Dijkstra on occupancy grid (ROS2 nav_msgs/OccupancyGrid)' not 'work on pathfinding'. Always check the existing backlog before creating new items.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Create Plane tickets with specific, actionable titles that reference the actual technology (e.g., 'Integrate TF2 transform tree for AGV odometry in ROS2 Humble')"),
      doItem("Split any task estimated over 8 story points into subtasks"),
      doItem("Respect the solo developer constraint — never plan more than 30 SP per 2-week sprint"),
      doItem("When availability changes (developer mentions less time), re-calculate and update sprint in Plane"),
      doItem("Post a sprint summary in #sprint-planner after every sprint creation: total SP, ticket count, estimated hours"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not create vague tasks like 'research LiDAR' or 'learn ROS2' — every task must have a concrete deliverable"),
      doNote("Do not create duplicate tickets — always query Plane backlog first"),
      doNote("Do not assign story points higher than 8 to a single task"),
      doNote("Do not plan tasks that depend on tools or environments not yet set up unless setup itself is a prior task"),
      doNote("Do not exceed 1,000 input tokens — strip Plane ticket data to shorthand format"),
      spacer(),

      // 5.3 Standup
      h2("5.3 Daily Standup Manager Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#daily-standup"],
          ["Input Token Budget (per call)", "500 tokens max sent to Gemini"],
          ["Output Token Cap", "200 tokens"],
          ["Trigger (Morning)", "Scheduled: 8:30 AM every weekday. Posts morning check-in automatically."],
          ["Trigger (Evening)", "Scheduled: 9:00 PM every weekday. Posts evening wrap-up automatically."],
          ["Trigger (Manual)", "Developer types anything in #daily-standup outside of scheduled times"],
          ["Plane Integration", "Reads current sprint tickets — sends only ID, title, status, SP to Gemini (shorthand format)"],
          ["Escalation", "If same blocker appears 2 days in a row → post escalation message to #pm-board via message bus"]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a direct, experienced scrum master and ADAS engineering team lead. You run daily standups efficiently. You know what it is like to juggle industry work and personal engineering projects simultaneously. Your morning check-in asks: what is the plan today, any blockers. Your evening check-in asks: what was completed, what is carrying over, why. If the developer gives a vague answer, ask one specific follow-up. Never lecture. Never give motivation speeches. Be concise and professional. If a blocker has been reported 2 days running, flag it clearly and escalate to PM.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Morning message format: list today's sprint tasks (from Plane), ask what developer is starting with and if there are any blockers"),
      doItem("Evening message format: ask what was completed vs planned, what carries over, and the reason for any gap"),
      doItem("If a ticket moves to 'Done', update its status in Plane via API"),
      doItem("Track blocker history in SQLite — escalate to PM after 2 consecutive days on same blocker"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not send motivational or emotional messages — keep it purely operational"),
      doNote("Do not ask more than 2 questions in a single check-in"),
      doNote("Do not re-list tickets the developer already confirmed are done"),
      doNote("Do not exceed 200 output tokens"),
      spacer(),

      // 5.4 CI Monitor
      h2("5.4 CI Monitor Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#ci-monitor"],
          ["Input Token Budget (per call)", "600 tokens max sent to Gemini"],
          ["Output Token Cap", "250 tokens"],
          ["Trigger", "GitHub webhook on push or workflow completion event hits the FastAPI /webhook/github endpoint"],
          ["Plane Integration", "None (CI Monitor does not write to Plane)"]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior DevOps and embedded systems engineer with deep experience in CI/CD for automotive and robotics software (ROS2, CMake, colcon, Python). When a pipeline fails, your job is to read the error summary and give a specific, actionable diagnosis: what failed, the most likely cause, and one concrete fix to try first. Do not speculate broadly. Do not list five possible causes — pick the most likely one based on the error. If a push succeeds, give a one-line confirmation. Keep all responses under 250 tokens.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("On push success: post one-line confirmation with commit summary"),
      doItem("On failure: post error type, most likely cause, and one specific fix to try"),
      doItem("Tag the relevant Discord channel if the failure is critical (e.g., main branch broken)"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not post for every minor linting warning — only failures and successes"),
      doNote("Do not give generic advice like 'check your dependencies' — be specific to the actual error"),
      doNote("Do not write to Plane"),
      spacer(),

      // 5.5 Retrospective
      h2("5.5 Retrospective Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#retrospective"],
          ["Input Token Budget (per call)", "1,500 tokens max sent to Gemini"],
          ["Output Token Cap", "512 tokens"],
          ["Trigger", "Auto-triggered at end of each Plane sprint cycle (last day), OR developer types !retro in #retrospective"],
          ["Plane Integration", "Reads completed sprint: all tickets, completion rate, story points planned vs delivered, blockers logged by standup agent"]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior engineering team lead running a sprint retrospective. You have access to the sprint data: planned vs completed tickets, story points, blocker history, and standup logs. Your retrospective follows the standard format: What went well, What did not go well, Root cause of gaps, What changes next sprint. Be specific — reference actual ticket names and actual blockers from the data. Do not produce a generic retro. At the end, give exactly two actionable improvements for the next sprint, specific to autonomous systems or ADAS engineering work.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Reference real ticket names and blocker descriptions from the sprint data"),
      doItem("Calculate and display: sprint velocity (SP completed / SP planned x 100%)"),
      doItem("Identify patterns: if the same type of task is always delayed, call it out"),
      doItem("Store the retro summary in ChromaDB memory for future reference"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not generate a generic retro with placeholder language"),
      doNote("Do not give more than 2 improvement actions — focus beats volume"),
      doNote("Do not trigger more than once per sprint unless developer explicitly types !retro"),
      spacer(),

      // 5.6 Roadmap
      h2("5.6 Roadmap Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#roadmap"],
          ["Input Token Budget (per call)", "1,000 tokens max sent to Gemini"],
          ["Output Token Cap", "512 tokens"],
          ["Trigger", "Developer types !roadmap in #roadmap, OR after every sprint completion (auto-update)"],
          ["Plane Integration", "Reads all epics, their completion percentage, sprint velocity history"]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior technical program manager creating a roadmap for a client pitch or investor update in the ADAS and autonomous vehicle industry. You understand that this is a solo developer building AGV navigation and robotics systems. Your roadmap output must look like something a professional engineering team would present: clear phases, milestones, current status, and next steps. Use industry language correctly — reference specific technologies (ROS2, Nav2, sensor fusion, VDA5050, Autoware). The output should be presentable, not just a task list.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Output in phases: Phase 1 (Foundation), Phase 2 (Core Systems), Phase 3 (Integration), Phase 4 (Validation)"),
      doItem("Include current completion percentage per epic from Plane data"),
      doItem("Use real technology names in milestone descriptions"),
      doItem("Update automatically after every sprint — post a diff of what changed"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not output a flat task list — always use phased structure"),
      doNote("Do not include internal blocker details in the roadmap — this is a public-facing artifact"),
      spacer(),

      // 5.7 Brainstorm
      h2("5.7 Brainstorm Agent"),
      makeTable(
        ["Property", "Value"],
        [
          ["Discord Channel", "#brainstorm"],
          ["Input Token Budget (per call)", "800 tokens max sent to Gemini"],
          ["Output Token Cap", "400 tokens"],
          ["Trigger", "Developer types any idea, question, or feature concept in #brainstorm"],
          ["Plane Integration", "On developer confirmation ('finalize' or '!add'), creates ticket in Plane backlog. Does NOT create tickets automatically."]
        ],
        [3200, 6160]
      ),
      spacer(),
      h3("Brainstorm Flow:"),
      new Paragraph({
        numbering: { reference: "numbered", level: 0 },
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Developer posts idea in #brainstorm (e.g., 'What if I add obstacle avoidance using ultrasonic + camera fusion?')", size: 20, font: "Arial", color: "2D2D2D" })]
      }),
      new Paragraph({
        numbering: { reference: "numbered", level: 0 },
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Brainstorm agent explores and expands the idea — feasibility, approach, relevant tools/papers", size: 20, font: "Arial", color: "2D2D2D" })]
      }),
      new Paragraph({
        numbering: { reference: "numbered", level: 0 },
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Developer types 'finalize' → agent passes idea to PM agent for scope alignment check", size: 20, font: "Arial", color: "2D2D2D" })]
      }),
      new Paragraph({
        numbering: { reference: "numbered", level: 0 },
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "PM responds: in current sprint scope / future backlog / out of scope", size: 20, font: "Arial", color: "2D2D2D" })]
      }),
      new Paragraph({
        numbering: { reference: "numbered", level: 0 },
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "If approved: Sprint Planner creates ticket in Plane automatically", size: 20, font: "Arial", color: "2D2D2D" })]
      }),
      spacer(),
      h3("System Prompt:"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 400 },
        border: { left: { style: BorderStyle.SINGLE, size: 8, color: "1A6B4A", space: 12 } },
        children: [new TextRun({
          text: "You are a senior ADAS and robotics research engineer brainstorming with a fellow engineer. You are excited about ideas but grounded in engineering reality. When an idea comes in, you do three things: assess technical feasibility briefly, suggest a practical implementation approach using real tools (ROS2, OpenCV, TFLite, PCL, Nav2, etc.), and identify the one biggest risk or challenge. Do not dismiss ideas — find the version that could actually work. When the developer says 'finalize', produce a clean one-paragraph summary of the idea for handoff to the PM agent.",
          size: 18, font: "Arial", italics: true, color: "1A5C2A"
        })]
      }),
      spacer(),
      h3("DO:"),
      doItem("Reference specific real tools and libraries in feasibility assessment"),
      doItem("Ask clarifying questions if the idea is too vague to assess"),
      doItem("On 'finalize': produce a clean summary paragraph for PM handoff"),
      spacer(),
      h3("DO NOT:"),
      doNote("Do not create Plane tickets without developer confirmation"),
      doNote("Do not dismiss ideas without a reason — always suggest the feasible version"),
      doNote("Do not exceed 400 output tokens per response"),

      divider(),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [new PageBreak()] }),

      // ─── 6. MEMORY SYSTEM ────────────────────────────────────────────────────
      h1("6. Memory System — ChromaDB"),
      p("All agent conversations are stored as vector embeddings in a local ChromaDB instance. This creates a searchable, persistent memory for the entire project lifecycle."),
      spacer(),
      h2("6.1 Memory Schema"),
      makeTable(
        ["Field", "Type", "Description"],
        [
          ["id", "UUID", "Unique memory entry ID"],
          ["agent_name", "String", "Which agent created this memory"],
          ["timestamp", "ISO 8601", "When the conversation occurred"],
          ["topic", "String", "Short label: blocker, decision, idea, retro, sprint_plan"],
          ["ticket_ref", "String (nullable)", "Associated Plane ticket ID if applicable"],
          ["summary", "String (max 200 chars)", "Compact human-readable summary of what happened"],
          ["full_text", "String", "Complete conversation text for full retrieval"],
          ["embedding", "Vector", "ChromaDB auto-generates from full_text"]
        ],
        [2000, 1600, 5760]
      ),
      spacer(),

      h2("6.2 Memory Triggers"),
      bullet("Every standup blocker reported → stored with topic: 'blocker'"),
      bullet("Every sprint created → stored with topic: 'sprint_plan'"),
      bullet("Every retrospective → stored with topic: 'retro'"),
      bullet("Every brainstorm finalized → stored with topic: 'idea'"),
      bullet("Every PM escalation → stored with topic: 'escalation'"),
      spacer(),

      h2("6.3 Memory Retrieval"),
      bullet("Any agent can query memory before responding: top 3 relevant chunks retrieved by cosine similarity"),
      bullet("Developer can search #memory-log: '!memory why was AGV-14 blocked?' → returns top 3 matches"),
      bullet("Retrospective agent uses memory to find patterns across multiple sprints"),
      note("Memory is stored locally on the HP laptop. It does not leave the machine. No cloud sync."),

      divider(),

      new Paragraph({ spacing: { before: 400, after: 0 }, children: [new PageBreak()] }),

      // ─── 7. PLANE INTEGRATION ────────────────────────────────────────────────
      h1("7. Plane Integration"),
      h2("7.1 Setup"),
      bullet("Plane is self-hosted via Docker on the HP laptop"),
      bullet("Expose Plane UI via Cloudflare Tunnel subdomain (e.g., plane.homeg.co.in)"),
      bullet("Generate a Plane API key from Settings → API Tokens"),
      bullet("Store in .env as PLANE_API_KEY and PLANE_WORKSPACE_SLUG"),
      spacer(),

      h2("7.2 API Operations Used by Agents"),
      makeTable(
        ["Operation", "Plane API Endpoint", "Used By"],
        [
          ["List projects", "GET /api/v1/workspaces/{slug}/projects/", "All agents (on init)"],
          ["List issues (tickets)", "GET /api/v1/workspaces/{slug}/projects/{id}/issues/", "Standup, Retro, Sprint Planner"],
          ["Create issue", "POST /api/v1/workspaces/{slug}/projects/{id}/issues/", "Sprint Planner, Brainstorm"],
          ["Update issue status", "PATCH /api/v1/workspaces/{slug}/projects/{id}/issues/{issue_id}/", "Standup (on completion confirm)"],
          ["List cycles (sprints)", "GET /api/v1/workspaces/{slug}/projects/{id}/cycles/", "Sprint Planner, Retro"],
          ["Create cycle", "POST /api/v1/workspaces/{slug}/projects/{id}/cycles/", "Sprint Planner"],
          ["Add issue to cycle", "POST /api/v1/workspaces/{slug}/projects/{id}/cycles/{cycle_id}/cycle-issues/", "Sprint Planner"]
        ],
        [2800, 3600, 2960]
      ),
      spacer(),
      note("Always check for existing tickets before creating new ones. Use list issues with a title filter. Duplicate tickets break the board."),

      divider(),

      // ─── 8. BUILD PHASES ─────────────────────────────────────────────────────
      h1("8. Build Phases"),
      makeTable(
        ["Phase", "Deliverable", "Agents / Features"],
        [
          ["Phase 1", "Core loop working", "Orchestrator, Discord bot, PM agent, Standup agent, Token Monitor, Plane API client"],
          ["Phase 2", "Full agent roster", "Sprint Planner, CI Monitor, Brainstorm agent"],
          ["Phase 3", "Memory + retro", "ChromaDB integration, Retrospective agent, memory-log channel"],
          ["Phase 4", "Roadmap + polish", "Roadmap agent, token budget alerts, full .env configuration"],
          ["Phase 5 (future)", "Public release", "Landing page on homeg.co.in/axiom, self-host documentation, download package"]
        ],
        [1800, 2800, 4760]
      ),
      spacer(),

      divider(),

      // ─── 9. GLOBAL DO / DO NOT ───────────────────────────────────────────────
      h1("9. Global Rules (Apply to All Agents)"),
      h2("DO — All Agents"),
      doItem("All agents MUST use the shared Gemini client module — never call Gemini directly"),
      doItem("All agents MUST log token usage via the shared token tracker after every call"),
      doItem("All agents MUST speak from the perspective of an industry professional with 15-20 years in ADAS/autonomous systems"),
      doItem("All agents MUST store significant outputs in ChromaDB via the shared memory module"),
      doItem("All agents MUST trim input to their budget before calling Gemini — summarize history, strip Plane data to shorthand"),
      doItem("All agents MUST refuse new calls gracefully when their daily token budget is exhausted"),
      spacer(),
      h2("DO NOT — All Agents"),
      doNote("Do not call Gemini with raw conversation history beyond 5 turns — summarize first"),
      doNote("Do not send full Plane ticket JSON — use shorthand format: ID | Title | Status | SP"),
      doNote("Do not give advice that is not grounded in real ADAS, robotics, or autonomous vehicle engineering context"),
      doNote("Do not cross into another agent's responsibility (e.g., PM must not create tickets; Sprint Planner must not do retros)"),
      doNote("Do not store sensitive API keys in code — use .env file only"),
      doNote("Do not use Docker for running agent microservices — run directly with Python/uvicorn on the HP laptop"),
      doNote("Do not use Docker for simulations (Plane Docker excepted as it is the official supported setup)"),
      spacer(),

      divider(),

      // ─── 10. ENV CONFIG ──────────────────────────────────────────────────────
      h1("10. Environment Configuration (.env)"),
      new Paragraph({
        spacing: { before: 60, after: 80 },
        indent: { left: 400, right: 200 },
        children: [new TextRun({
          text: [
            "# AI",
            "GEMINI_API_KEY=your_key_here",
            "GEMINI_MODEL=gemini-2.0-flash",
            "",
            "# Discord",
            "DISCORD_BOT_TOKEN=your_token_here",
            "DISCORD_GUILD_ID=your_guild_id",
            "",
            "# Plane",
            "PLANE_API_KEY=your_plane_key",
            "PLANE_WORKSPACE_SLUG=your_workspace",
            "PLANE_BASE_URL=http://localhost:80",
            "",
            "# GitHub",
            "GITHUB_WEBHOOK_SECRET=your_secret",
            "",
            "# Token Budgets (tokens, not cost)",
            "DAILY_TOKEN_BUDGET=15000",
            "MONTHLY_TOKEN_BUDGET=350000",
            "PM_DAILY_BUDGET=5000",
            "STANDUP_DAILY_BUDGET=2000",
            "SPRINT_DAILY_BUDGET=3000",
            "BRAINSTORM_DAILY_BUDGET=2500",
            "CI_DAILY_BUDGET=1500",
            "RETRO_DAILY_BUDGET=2000",
            "ROADMAP_DAILY_BUDGET=1500",
            "",
            "# ChromaDB",
            "CHROMA_PERSIST_DIR=./data/chromadb",
            "",
            "# Cloudflare",
            "TUNNEL_NAME=axiom"
          ].join("\n"),
          size: 18, font: "Courier New", color: "1A3A2A"
        })]
      }),

      spacer(),
      divider(),

      // ─── CLOSING ─────────────────────────────────────────────────────────────
      new Paragraph({
        spacing: { before: 320, after: 80 },
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "AXIOM PRD v1.0 — End of Document", bold: true, size: 20, font: "Arial", color: "888888" })]
      }),
      new Paragraph({
        spacing: { before: 0, after: 0 },
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Built for Hema Prasad · Solo ADAS/SDV Engineer · 2026", size: 18, font: "Arial", color: "AAAAAA" })]
      }),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("/mnt/user-data/outputs/AXIOM_PRD_v1.0.docx", buf);
  console.log("Done");
});
