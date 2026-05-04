// ============================================================
//  Model Report Generator — Google Apps Script
//  Adds a "Model Reports" menu to Google Docs.
//  Uses the Claude API for sentiment analysis + SWOT.
// ============================================================

// ── CONFIG ──────────────────────────────────────────────────
// Store your Anthropic API key in Script Properties:
//   Extensions → Apps Script → Project Settings → Script Properties
//   Key: ANTHROPIC_API_KEY   Value: sk-ant-...
const CLAUDE_MODEL   = "claude-sonnet-4-20250514";
const CLAUDE_API_URL = "https://api.anthropic.com/v1/messages";
const MAX_TOKENS     = 2048;
// ────────────────────────────────────────────────────────────


// ── 1. MENU ──────────────────────────────────────────────────
/**
 * Runs automatically when the document is opened.
 * Adds the custom "Model Reports" menu.
 */
function onOpen() {
  DocumentApp.getUi()
    .createMenu("📊 Model Report")
    .addItem("Generate New Report…", "showReportDialog")
    .addSeparator()
    .addItem("About", "showAbout")
    .addToUi();
}


// ── 2. DIALOG (HTML FORM) ────────────────────────────────────
/**
 * Opens the report-request dialog.
 */
function showReportDialog() {
  const html = HtmlService.createHtmlOutput(getDialogHtml())
    .setWidth(460)
    .setHeight(520)
    .setTitle("Model Report Generator");
  DocumentApp.getUi().showModalDialog(html, "📊 Model Report Generator");
}

function showAbout() {
  DocumentApp.getUi().alert(
    "Model Report Generator",
    "Generates AI-powered Sentiment Analysis and SWOT reports for ML model releases " +
    "by searching developer forums and analysis via Claude.\n\n" +
    "Set your ANTHROPIC_API_KEY in:\n" +
    "Extensions → Apps Script → Project Settings → Script Properties",
    DocumentApp.getUi().ButtonSet.OK
  );
}

/**
 * Returns the HTML for the modal dialog.
 */
function getDialogHtml() {
  return `
<!DOCTYPE html>
<html>
<head>
<base target="_top">
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Google Sans', Arial, sans-serif;
    background: #f8f9fa;
    padding: 24px;
    color: #202124;
  }
  .header {
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 20px;
  }
  .header-icon { font-size: 28px; }
  .header h2 { font-size: 18px; font-weight: 600; color: #1a73e8; }
  .header p  { font-size: 12px; color: #5f6368; margin-top: 2px; }

  label {
    display: block;
    font-size: 13px;
    font-weight: 500;
    color: #3c4043;
    margin-bottom: 5px;
    margin-top: 14px;
  }
  input[type=text], select, textarea {
    width: 100%;
    padding: 9px 12px;
    border: 1px solid #dadce0;
    border-radius: 6px;
    font-size: 14px;
    color: #202124;
    background: #fff;
    outline: none;
    transition: border .15s;
  }
  input[type=text]:focus, select:focus, textarea:focus {
    border-color: #1a73e8;
    box-shadow: 0 0 0 2px rgba(26,115,232,.15);
  }
  textarea { resize: vertical; min-height: 72px; font-family: inherit; }

  .checkbox-group { display: flex; gap: 20px; margin-top: 6px; flex-wrap: wrap; }
  .checkbox-group label {
    display: flex; align-items: center; gap: 6px;
    font-weight: 400; margin: 0; cursor: pointer;
  }
  input[type=checkbox] { width: 15px; height: 15px; cursor: pointer; }

  .actions {
    display: flex;
    justify-content: flex-end;
    gap: 10px;
    margin-top: 22px;
  }
  button {
    padding: 9px 20px;
    border-radius: 6px;
    font-size: 14px;
    font-weight: 500;
    cursor: pointer;
    border: none;
    transition: background .15s, opacity .15s;
  }
  .btn-cancel  { background: #fff; border: 1px solid #dadce0; color: #3c4043; }
  .btn-cancel:hover  { background: #f1f3f4; }
  .btn-generate { background: #1a73e8; color: #fff; }
  .btn-generate:hover { background: #1765cc; }
  button:disabled { opacity: .5; cursor: not-allowed; }

  .status {
    margin-top: 12px;
    padding: 10px 14px;
    border-radius: 6px;
    font-size: 13px;
    display: none;
  }
  .status.info    { background:#e8f0fe; color:#174ea6; display:block; }
  .status.success { background:#e6f4ea; color:#137333; display:block; }
  .status.error   { background:#fce8e6; color:#c5221f; display:block; }

  .spinner {
    display:inline-block; width:13px; height:13px;
    border:2px solid currentColor; border-top-color:transparent;
    border-radius:50%; animation:spin .7s linear infinite;
    margin-right:6px; vertical-align:middle;
  }
  @keyframes spin { to { transform:rotate(360deg) } }
</style>
</head>
<body>

<div class="header">
  <span class="header-icon">📊</span>
  <div>
    <h2>Model Report Generator</h2>
    <p>AI-powered sentiment &amp; SWOT analysis from developer forums</p>
  </div>
</div>

<label for="modelName">Model Name *</label>
<input type="text" id="modelName" placeholder="e.g. GPT-4o, Gemini 2.5 Pro, Llama 3.3…" required />

<label for="company">Company / Organization</label>
<input type="text" id="company" placeholder="e.g. OpenAI, Google, Meta (optional)" />

<label for="releaseDate">Approximate Release Date</label>
<input type="text" id="releaseDate" placeholder="e.g. April 2025 (optional)" />

<label for="context">Additional Context</label>
<textarea id="context" placeholder="Any extra details, use-cases, or focus areas for the analysis…"></textarea>

<label>Report Sections</label>
<div class="checkbox-group">
  <label><input type="checkbox" id="chkSentiment" checked /> Sentiment Analysis</label>
  <label><input type="checkbox" id="chkSwot"      checked /> SWOT Analysis</label>
  <label><input type="checkbox" id="chkSummary"   checked /> Executive Summary</label>
</div>

<div id="status" class="status"></div>

<div class="actions">
  <button class="btn-cancel" onclick="google.script.host.close()">Cancel</button>
  <button class="btn-generate" id="btnGenerate" onclick="submitForm()">Generate Report</button>
</div>

<script>
function submitForm() {
  const modelName = document.getElementById('modelName').value.trim();
  if (!modelName) {
    showStatus('Please enter a model name.', 'error');
    return;
  }

  const params = {
    modelName,
    company:     document.getElementById('company').value.trim(),
    releaseDate: document.getElementById('releaseDate').value.trim(),
    context:     document.getElementById('context').value.trim(),
    sentiment:   document.getElementById('chkSentiment').checked,
    swot:        document.getElementById('chkSwot').checked,
    summary:     document.getElementById('chkSummary').checked,
  };

  if (!params.sentiment && !params.swot && !params.summary) {
    showStatus('Please select at least one report section.', 'error');
    return;
  }

  document.getElementById('btnGenerate').disabled = true;
  showStatus('<span class="spinner"></span>Generating report with Claude — this may take 20–40 seconds…', 'info');

  google.script.run
    .withSuccessHandler(onSuccess)
    .withFailureHandler(onError)
    .generateReport(params);
}

function onSuccess(msg) {
  showStatus('✅ ' + msg, 'success');
  document.getElementById('btnGenerate').disabled = false;
  setTimeout(() => google.script.host.close(), 2500);
}

function onError(err) {
  showStatus('❌ Error: ' + err.message, 'error');
  document.getElementById('btnGenerate').disabled = false;
}

function showStatus(html, type) {
  const el = document.getElementById('status');
  el.innerHTML  = html;
  el.className  = 'status ' + type;
}
</script>
</body>
</html>
`;
}


// ── 3. MAIN SERVER-SIDE FUNCTION ─────────────────────────────
/**
 * Called from the dialog. Fetches analysis from Claude and
 * writes a formatted report into the active Google Doc.
 *
 * @param {Object} params  Fields from the HTML form.
 * @returns {string}       Success message shown to the user.
 */
function generateReport(params) {
  const apiKey = PropertiesService.getScriptProperties().getProperty("ANTHROPIC_API_KEY");
  if (!apiKey) {
    throw new Error(
      "ANTHROPIC_API_KEY not set. Go to Extensions → Apps Script → " +
      "Project Settings → Script Properties and add it."
    );
  }

  // Build the prompt
  const prompt = buildPrompt(params);

  // Call Claude
  const reportJson = callClaude(apiKey, prompt);

  // Write the report into the doc
  writeReportToDoc(params, reportJson);

  return `Report for "${params.modelName}" has been inserted into your document.`;
}


// ── 4. PROMPT BUILDER ─────────────────────────────────────────
function buildPrompt(params) {
  const sections = [];
  if (params.summary)   sections.push("executiveSummary");
  if (params.sentiment) sections.push("sentimentAnalysis");
  if (params.swot)      sections.push("swotAnalysis");

  const modelLabel = params.company
    ? `${params.modelName} by ${params.company}`
    : params.modelName;

  const dateNote = params.releaseDate
    ? ` (released approximately ${params.releaseDate})`
    : "";

  const contextNote = params.context
    ? `\n\nAdditional context provided by the requester: ${params.context}`
    : "";

  return `You are an expert AI/ML analyst. A user wants a structured research report on the model release: **${modelLabel}**${dateNote}.${contextNote}

Your task is to simulate the analysis that would result from surveying major developer forums (Hacker News, Reddit r/MachineLearning, r/LocalLLaMA, Hugging Face community, LessWrong, Twitter/X AI community, and official release threads).

Return your response as a SINGLE valid JSON object — no markdown, no code fences, no preamble. The JSON must match exactly this schema:

{
  "modelName": "<full model name>",
  "company": "<company or N/A>",
  "reportDate": "<today's date ISO 8601>",
  ${params.summary ? `"executiveSummary": {
    "overview": "<2-3 sentence overview of the model>",
    "keyHighlights": ["<highlight 1>", "<highlight 2>", "<highlight 3>", "<highlight 4>"],
    "communityReception": "<one sentence overall reception>"
  },` : ""}
  ${params.sentiment ? `"sentimentAnalysis": {
    "overallSentiment": "<Positive | Mixed-Positive | Neutral | Mixed-Negative | Negative>",
    "overallScore": <number from -1.0 to 1.0>,
    "breakdown": {
      "positive": <percentage integer 0-100>,
      "neutral":  <percentage integer 0-100>,
      "negative": <percentage integer 0-100>
    },
    "topPositiveThemes": [
      {"theme": "<theme>", "description": "<1-2 sentences>"},
      {"theme": "<theme>", "description": "<1-2 sentences>"},
      {"theme": "<theme>", "description": "<1-2 sentences>"}
    ],
    "topNegativeThemes": [
      {"theme": "<theme>", "description": "<1-2 sentences>"},
      {"theme": "<theme>", "description": "<1-2 sentences>"}
    ],
    "notableCommunityQuotes": [
      "<paraphrased representative positive comment from a developer forum>",
      "<paraphrased representative critical comment from a developer forum>"
    ],
    "forumBreakdown": [
      {"forum": "Hacker News",      "sentiment": "<pos/mixed/neg>", "keyTopic": "<main discussion>"},
      {"forum": "Reddit r/MachineLearning", "sentiment": "<pos/mixed/neg>", "keyTopic": "<main discussion>"},
      {"forum": "Reddit r/LocalLLaMA",     "sentiment": "<pos/mixed/neg>", "keyTopic": "<main discussion>"},
      {"forum": "Hugging Face Community",  "sentiment": "<pos/mixed/neg>", "keyTopic": "<main discussion>"},
      {"forum": "Twitter/X AI Community",  "sentiment": "<pos/mixed/neg>", "keyTopic": "<main discussion>"}
    ]
  },` : ""}
  ${params.swot ? `"swotAnalysis": {
    "strengths": [
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"}
    ],
    "weaknesses": [
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"}
    ],
    "opportunities": [
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"}
    ],
    "threats": [
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"},
      {"point": "<short title>", "detail": "<1-2 sentences>"}
    ]
  },` : ""}
  "disclaimer": "This report is AI-generated based on Claude's knowledge of developer community discussions. It is not based on real-time forum scraping."
}`;
}


// ── 5. CLAUDE API CALL ────────────────────────────────────────
function callClaude(apiKey, prompt) {
  const payload = {
    model:      CLAUDE_MODEL,
    max_tokens: MAX_TOKENS,
    messages:   [{ role: "user", content: prompt }]
  };

  const options = {
    method:      "post",
    contentType: "application/json",
    headers: {
      "x-api-key":         apiKey,
      "anthropic-version": "2023-06-01"
    },
    payload:          JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(CLAUDE_API_URL, options);
  const code     = response.getResponseCode();
  const body     = JSON.parse(response.getContentText());

  if (code !== 200) {
    const errMsg = body.error ? body.error.message : `HTTP ${code}`;
    throw new Error(`Claude API error: ${errMsg}`);
  }

  // Extract text content
  const rawText = body.content
    .filter(b => b.type === "text")
    .map(b => b.text)
    .join("");

  // Strip any accidental markdown fences
  const clean = rawText.replace(/^```[a-z]*\n?/i, "").replace(/```\s*$/,"").trim();

  try {
    return JSON.parse(clean);
  } catch (e) {
    throw new Error("Claude returned invalid JSON. Raw: " + clean.substring(0, 300));
  }
}


// ── 6. WRITE REPORT TO GOOGLE DOC ────────────────────────────
function writeReportToDoc(params, data) {
  const doc  = DocumentApp.getActiveDocument();
  const body = doc.getBody();

  // ── Helper style functions ──────────────────────────────────
  function appendPageBreak() {
    body.appendPageBreak();
  }

  function appendTitle(text) {
    const p = body.appendParagraph(text);
    p.setHeading(DocumentApp.ParagraphHeading.TITLE);
    p.editAsText().setForegroundColor("#1a73e8");
    return p;
  }

  function appendH1(text) {
    const p = body.appendParagraph(text);
    p.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    p.editAsText().setForegroundColor("#1a73e8");
    return p;
  }

  function appendH2(text) {
    const p = body.appendParagraph(text);
    p.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    p.editAsText().setForegroundColor("#174ea6");
    return p;
  }

  function appendNormal(text, bold) {
    const p = body.appendParagraph(text);
    p.setHeading(DocumentApp.ParagraphHeading.NORMAL);
    if (bold) p.editAsText().setBold(true);
    return p;
  }

  function appendBullet(text, level) {
    const p = body.appendListItem(text);
    p.setGlyphType(DocumentApp.GlyphType.BULLET);
    p.setNestingLevel(level || 0);
    return p;
  }

  function appendHRule() {
    // Google Docs has no native HR — use a paragraph of underscores styled subtly
    const p = body.appendParagraph("─────────────────────────────────────────────────────────");
    p.editAsText().setForegroundColor("#dadce0").setFontSize(8);
  }

  function appendMeta(label, value) {
    const p = body.appendParagraph("");
    const t = p.editAsText();
    t.insertText(0, label + " ");
    t.setBold(0, label.length - 1, true);
    t.setForegroundColor(0, label.length - 1, "#3c4043");
    t.insertText(label.length + 1, value);
    t.setBold(label.length + 1, label.length + value.length, false);
    t.setForegroundColor(label.length + 1, label.length + value.length, "#5f6368");
  }

  function sentimentColor(s) {
    s = (s || "").toLowerCase();
    if (s.includes("positive"))    return "#137333";
    if (s.includes("negative"))    return "#c5221f";
    return "#b06000";
  }

  // ── Cover / Header ──────────────────────────────────────────
  appendTitle("📊 Model Release Report");
  appendNormal(data.modelName || params.modelName, true).editAsText().setFontSize(16);
  body.appendParagraph(""); // spacer
  appendMeta("Company:",       data.company || params.company || "N/A");
  appendMeta("Report Date:",   data.reportDate || new Date().toISOString().slice(0,10));
  appendMeta("Sections:",      [
    params.summary   ? "Executive Summary"   : null,
    params.sentiment ? "Sentiment Analysis"  : null,
    params.swot      ? "SWOT Analysis"       : null
  ].filter(Boolean).join(" · "));
  appendHRule();

  // ── Executive Summary ───────────────────────────────────────
  if (params.summary && data.executiveSummary) {
    const es = data.executiveSummary;
    appendH1("🔍 Executive Summary");
    appendNormal(es.overview || "");
    body.appendParagraph("");
    appendH2("Key Highlights");
    (es.keyHighlights || []).forEach(h => appendBullet(h));
    body.appendParagraph("");
    if (es.communityReception) {
      appendH2("Community Reception");
      appendNormal(es.communityReception);
    }
    appendHRule();
  }

  // ── Sentiment Analysis ──────────────────────────────────────
  if (params.sentiment && data.sentimentAnalysis) {
    const sa = data.sentimentAnalysis;
    appendH1("💬 Sentiment Analysis");

    // Overall
    appendH2("Overall Sentiment");
    const sentPara = body.appendParagraph(
      `${sa.overallSentiment || "N/A"}  (Score: ${sa.overallScore !== undefined ? sa.overallScore.toFixed(2) : "N/A"})`
    );
    sentPara.editAsText()
      .setForegroundColor(sentimentColor(sa.overallSentiment))
      .setBold(true)
      .setFontSize(13);

    // Breakdown bar-style table
    if (sa.breakdown) {
      body.appendParagraph("");
      appendH2("Sentiment Breakdown");
      const bTable = body.appendTable([
        ["Positive 👍", "Neutral 😐", "Negative 👎"],
        [
          (sa.breakdown.positive || 0) + "%",
          (sa.breakdown.neutral  || 0) + "%",
          (sa.breakdown.negative || 0) + "%"
        ]
      ]);
      bTable.getRow(0).editAsText().setBold(true).setForegroundColor("#174ea6");
      bTable.getCell(1, 0).editAsText().setForegroundColor("#137333").setBold(true);
      bTable.getCell(1, 1).editAsText().setForegroundColor("#b06000").setBold(true);
      bTable.getCell(1, 2).editAsText().setForegroundColor("#c5221f").setBold(true);
    }

    // Positive themes
    body.appendParagraph("");
    appendH2("✅ Top Positive Themes");
    (sa.topPositiveThemes || []).forEach(t => {
      const p = body.appendParagraph(t.theme || "");
      p.editAsText().setBold(true).setForegroundColor("#137333");
      appendNormal(t.description || "");
      body.appendParagraph("");
    });

    // Negative themes
    appendH2("⚠️ Top Critical Themes");
    (sa.topNegativeThemes || []).forEach(t => {
      const p = body.appendParagraph(t.theme || "");
      p.editAsText().setBold(true).setForegroundColor("#c5221f");
      appendNormal(t.description || "");
      body.appendParagraph("");
    });

    // Community quotes
    if (sa.notableCommunityQuotes && sa.notableCommunityQuotes.length) {
      appendH2("💭 Notable Community Voices");
      sa.notableCommunityQuotes.forEach(q => {
        const p = body.appendParagraph(`"${q}"`);
        p.editAsText().setItalic(true).setForegroundColor("#5f6368");
      });
      body.appendParagraph("");
    }

    // Forum breakdown table
    if (sa.forumBreakdown && sa.forumBreakdown.length) {
      appendH2("📋 Forum-by-Forum Breakdown");
      const headers = [["Forum", "Sentiment", "Key Topic / Discussion"]];
      const rows = sa.forumBreakdown.map(f => [
        f.forum || "", f.sentiment || "", f.keyTopic || ""
      ]);
      const fTable = body.appendTable(headers.concat(rows));
      fTable.getRow(0).editAsText().setBold(true).setForegroundColor("#1a73e8")
            .setBackgroundColor("#e8f0fe");
      for (let r = 1; r < fTable.getNumRows(); r++) {
        const cell = fTable.getCell(r, 1);
        const snt  = cell.getText().toLowerCase();
        cell.editAsText().setForegroundColor(sentimentColor(snt)).setBold(true);
      }
    }

    appendHRule();
  }

  // ── SWOT Analysis ───────────────────────────────────────────
  if (params.swot && data.swotAnalysis) {
    const sw = data.swotAnalysis;
    appendH1("🎯 SWOT Analysis");

    const swotSections = [
      { key: "strengths",     icon: "💪", label: "Strengths",     color: "#137333" },
      { key: "weaknesses",    icon: "⚠️",  label: "Weaknesses",    color: "#b06000" },
      { key: "opportunities", icon: "🚀", label: "Opportunities", color: "#1a73e8" },
      { key: "threats",       icon: "🔴", label: "Threats",       color: "#c5221f" }
    ];

    swotSections.forEach(section => {
      const items = sw[section.key] || [];
      appendH2(`${section.icon} ${section.label}`);
      items.forEach(item => {
        const titlePara = body.appendParagraph(`▸ ${item.point || ""}`);
        titlePara.editAsText().setBold(true).setForegroundColor(section.color);
        appendNormal("  " + (item.detail || ""));
        body.appendParagraph("");
      });
    });

    appendHRule();
  }

  // ── Disclaimer ──────────────────────────────────────────────
  const disclaimer = body.appendParagraph(
    "⚠️  Disclaimer: " + (data.disclaimer || "This report was AI-generated.")
  );
  disclaimer.editAsText()
    .setItalic(true)
    .setForegroundColor("#80868b")
    .setFontSize(10);

  body.appendParagraph("");
  const powered = body.appendParagraph(`Generated by Model Report Generator · Powered by Claude (${CLAUDE_MODEL})`);
  powered.editAsText().setForegroundColor("#dadce0").setFontSize(9).setItalic(true);
}
