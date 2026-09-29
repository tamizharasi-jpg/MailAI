"""Create the print-ready, exactly 50-page MailMind AI capstone PDF.

The script preserves the report's academic structure and wording, condenses the
long-form chapters, lays out the existing application screenshots, and uses
Chromium's print engine so the output has deterministic A4 pages.
"""
from __future__ import annotations

import base64
import html
import re
import subprocess
from pathlib import Path

from docx import Document


ROOT = Path("/app")
SOURCE = ROOT / "MailMind_AI_Capstone_Report.docx"
ASSETS = ROOT / "report_assets"
HTML_OUT = ROOT / "MailMind_AI_Capstone_Report_50_Pages.html"
PDF_OUT = ROOT / "MailMind_AI_Capstone_Report_50_Pages.pdf"


def esc(value: str) -> str:
    return html.escape(value, quote=True)


def p(text: str, cls: str = "") -> str:
    return f'<p class="{cls}">{esc(text)}</p>'


def bullets(items: list[str]) -> str:
    return "<ul>" + "".join(f"<li>{esc(item)}</li>" for item in items) + "</ul>"


def table(headers: list[str], rows: list[list[str]], compact: bool = False) -> str:
    klass = "compact" if compact else ""
    head = "".join(f"<th>{esc(cell)}</th>" for cell in headers)
    body = "".join(
        "<tr>" + "".join(f"<td>{esc(str(cell))}</td>" for cell in row) + "</tr>"
        for row in rows
    )
    return f'<table class="{klass}"><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>'


def img_data(name: str) -> str:
    path = ASSETS / name
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


def figure(name: str, caption: str) -> str:
    return (
        '<figure class="screen">'
        f'<img src="{img_data(name)}" alt="{esc(caption)}">'
        f"<figcaption>{esc(caption)}</figcaption>"
        "</figure>"
    )


def diagram(lines: list[str]) -> str:
    return '<div class="diagram">' + "<br>".join(esc(line) for line in lines) + "</div>"


def read_chapters() -> dict[int, list[tuple[str, bool]]]:
    """Read the original report and retain its authored chapter prose."""
    document = Document(SOURCE)
    chapters: dict[int, list[tuple[str, bool]]] = {index: [] for index in range(1, 10)}
    current: int | None = None
    expect_number = False
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        match = re.fullmatch(r"CHAPTER\s+(\d+)", text)
        if match:
            current = int(match.group(1))
            expect_number = True
            continue
        if current is None:
            continue
        if expect_number:
            expect_number = False
            continue
        is_heading = bool(re.match(r"^\d+\.\d+", text)) or (
            len(text) < 90 and text.upper() == text and any(char.isalpha() for char in text)
        )
        chapters[current].append((text, is_heading or paragraph.style.name == "List Bullet"))
    return chapters


def chapter_pages(
    items: list[tuple[str, bool]], titles: list[str], max_chars: int = 2350
) -> list[str]:
    """Sequentially condense source prose into a fixed number of readable pages."""
    if not items:
        return [p("Content retained in the complete project archive.") for _ in titles]
    weights = [max(len(text), 120 if emphasized else 0) for text, emphasized in items]
    target = max(sum(weights) / len(titles), 1)
    groups: list[list[tuple[str, bool]]] = [[] for _ in titles]
    group = 0
    running = 0
    for item, weight in zip(items, weights):
        if group < len(titles) - 1 and running >= target:
            group += 1
            running = 0
        groups[group].append(item)
        running += weight

    output: list[str] = []
    for group_items in groups:
        headings = [item for item in group_items if item[1] and len(item[0]) < 120]
        prose = [item for item in group_items if item not in headings and len(item[0]) > 80]
        chosen: list[tuple[str, bool]] = []
        used = 0
        for item in group_items:
            text, emphasized = item
            if len(text) <= 80 and not emphasized:
                continue
            if used + len(text) <= max_chars or emphasized:
                chosen.append(item)
                used += len(text)
        if len(chosen) < 3 and prose:
            chosen = headings[:2] + prose[:4]
        body = []
        for text, emphasized in chosen:
            if emphasized and len(text) < 120:
                body.append(f"<h3>{esc(text)}</h3>")
            elif emphasized:
                body.append(f"<div class=\"bullet-line\">• {esc(text)}</div>")
            else:
                body.append(p(text))
        output.append("".join(body))
    return output


pages: list[str] = []


def add_page(title: str, body: str, footer: str = "", page_class: str = "") -> None:
    heading = f"<h1>{esc(title)}</h1>" if title else ""
    pages.append(
        f'<section class="page {page_class}"><main>{heading}{body}</main>'
        f'<footer>{esc(footer)}</footer></section>'
    )


# ---------------------------------------------------------------------------
# Front matter — seven pages, matching the supplied academic report format.
# ---------------------------------------------------------------------------
cover = "".join(
    [
        '<div class="cover-kicker">CAPSTONE PROJECT REPORT</div>',
        '<div class="cover-title">MAILMIND AI</div>',
        '<div class="cover-subtitle">AN EXPLAINABLE MACHINE LEARNING AND NLP PLATFORM FOR EMAIL INTELLIGENCE, PRIORITISATION AND PHISHING DETECTION</div>',
        '<div class="cover-block">Submitted by<br><strong>&lt;NAME OF THE STUDENT&gt;</strong><br>&lt;REGISTER NUMBER&gt;</div>',
        '<div class="cover-block">Submitted to the<br><strong>DEPARTMENT OF DATA SCIENCE</strong></div>',
        '<div class="cover-block">Under the guidance of<br><strong>&lt;Name of the Guide with Qualification&gt;</strong><br>&lt;Designation of the Guide&gt;</div>',
        '<div class="cover-block">in partial fulfilment of the requirements for the award of the degree of<br><strong>MASTER OF SCIENCE IN APPLIED DATA SCIENCE</strong></div>',
        '<div class="cover-institute">SRM INSTITUTE OF SCIENCE AND TECHNOLOGY<br><span>Ramapuram, Chennai – 89</span><br>OCTOBER 2026</div>',
    ]
)
add_page("", cover, page_class="cover")

certificate = (
    '<div class="institution">SRM INSTITUTE OF SCIENCE AND TECHNOLOGY<br>'
    '<span>FACULTY OF LIBERAL ARTS AND BUSINESS STUDIES<br>Ramapuram, Chennai<br>'
    'DEPARTMENT OF DATA SCIENCE</span></div>'
    '<h2>BONAFIDE CERTIFICATE</h2>'
    + p(
        'Certified that this Capstone Project report titled “MAILMIND AI – AN EXPLAINABLE MACHINE '
        'LEARNING AND NLP PLATFORM FOR EMAIL INTELLIGENCE, PRIORITISATION AND PHISHING DETECTION” '
        'is the bonafide work of <NAME OF THE STUDENT> <REG NO: > who carried out the Capstone '
        'Project work under my supervision.'
    )
    + '<div class="signature-grid"><div>Signature of Internal Guide<br><br>&lt;Name of the Guide&gt;<br>&lt;Designation&gt;</div>'
    '<div>Signature of Head of Department<br><br>Dr. N. VIJAYALAKSHMI<br>Associate Professor and Head</div></div>'
    + p('Submitted for the Capstone Project viva-voce examination held on ____________________.')
    + '<div class="signature-grid bottom"><div>Signature of Internal Examiner</div><div>Signature of External Examiner</div></div>'
)
add_page("", certificate, "ii")

abstract = (
    p('Electronic mail remains the primary channel of professional communication and a principal delivery route for spam, social engineering and credential phishing. Manual triage is expensive because every message must be read to establish whether it is genuine, important, actionable and safe to answer.')
    + p('MailMind AI is a desktop-first web platform that treats an email as a data object. It accepts pasted text or a supported file and applies cleaning, natural-language processing, feature engineering, semantic categorisation, priority scoring, spam and phishing assessment, evidence extraction and safety-gated reply generation. Every decision is returned with plain-language reasoning and verbatim evidence from the source message.')
    + p('The application uses React 19, TypeScript and Vite for the presentation tier, FastAPI and Pydantic v2 for the analytical service, and MongoDB for persistence. A locally hosted Ollama model can generate grounded response drafts; a deterministic fallback maintains availability when the model is unavailable. Suspicious and dangerous messages never receive generated replies.')
    + p('The platform exposes its data-science internals through a Dataset Explorer, an Exploratory Data Analysis dashboard, Model Insights and a Spam and Security Centre. Counts and descriptive statistics are computed from stored analyses. Any illustrative model evaluation is clearly labelled and is not represented as a live training result.')
    + p('Verification covered analytical invariants, REST schemas, negative cases and the complete browser journey. The resulting system demonstrates the applied-data-science lifecycle from acquisition and preparation through modelling, explainability, visualisation, deployment and human feedback.')
    + p('Keywords: Email Intelligence, NLP, Text Classification, Spam Detection, Phishing Detection, Explainable AI, Local LLM, Feature Engineering, EDA, Human-in-the-Loop Learning.', 'keywords')
)
add_page("ABSTRACT", abstract, "iii")

ack = (
    p('I extend my sincere gratitude to the leadership of SRM Institute of Science and Technology, Ramapuram, for providing the academic environment and facilities required to pursue the Master of Science in Applied Data Science programme.')
    + p('I thank the Dean and Deputy Deans of the Faculty of Liberal Arts and Business Studies for their encouragement and support throughout the Capstone Project. I record my heartfelt gratitude to Dr. N. Vijayalakshmi, Associate Professor and Head, Department of Data Science, for her valuable advice and suggestions.')
    + p('I express my profound gratitude to my guide, <GUIDE NAME>, <Designation>, Department of Data Science, for continuous supervision, constructive review and technical guidance during the design, implementation and evaluation of MailMind AI.')
    + p('Finally, I thank my family, friends and classmates for their motivation, patience and cooperation, and the faculty members whose teaching established the statistical, machine-learning and software-engineering foundations used in this project.')
    + '<div class="student-sign">&lt;STUDENT NAME&gt;</div>'
)
add_page("ACKNOWLEDGEMENT", ack, "iv")

add_page(
    "LIST OF TABLES",
    table(
        ["TABLE NO", "TITLE", "PAGE"],
        [
            ["2.1", "Hardware requirements", "6"], ["2.2", "Software requirements", "7"],
            ["3.1", "Existing and proposed system comparison", "12"], ["4.1", "REST interface specification", "18"],
            ["4.2", "Core analysis document fields", "19"], ["5.1", "Module responsibility matrix", "23"],
            ["5.2", "Engineered features", "24"], ["5.3", "Security indicators", "25"],
            ["6.1", "Unit and integration test cases", "31"], ["6.2", "End-to-end test cases", "32"],
            ["6.3", "Negative and resilience tests", "33"], ["8.1", "Condensed data dictionary", "41"],
        ],
    ),
    "v",
)

add_page(
    "LIST OF FIGURES",
    table(
        ["FIGURE NO", "TITLE", "PAGE"],
        [
            ["4.1", "Three-tier MailMind AI architecture", "14"], ["4.2", "Level-0 context diagram", "15"],
            ["4.3", "Analysis processing pipeline", "16"], ["8.1", "Landing and dashboard", "36"],
            ["8.2", "Analyze workspace and analysis verdict", "37"], ["8.3", "AI reply and Spam & Security Centre", "38"],
            ["8.4", "Model Insights and Dataset Explorer", "39"], ["8.5", "Exploratory Data Analysis views", "40"],
        ],
    ),
    "vi",
)

add_page(
    "TABLE OF CONTENTS",
    table(
        ["CHAPTER", "TITLE", "PAGE"],
        [
            ["", "ABSTRACT", "iii"], ["", "ACKNOWLEDGEMENT", "iv"], ["", "LIST OF TABLES", "v"],
            ["", "LIST OF FIGURES", "vi"], ["1", "INTRODUCTION", "1"],
            ["2", "WORKING ENVIRONMENT", "6"], ["3", "SYSTEM ANALYSIS", "9"],
            ["4", "SYSTEM DESIGN", "14"], ["5", "PROJECT DESCRIPTION", "21"],
            ["6", "SYSTEM TESTING", "30"], ["7", "CONCLUSION", "34"],
            ["8", "APPENDIX", "36"], ["9", "BIBLIOGRAPHY AND REFERENCES", "42"],
        ],
    ),
    "vii",
)


chapters = read_chapters()


# Chapter 1 — five pages of condensed original prose.
chapter_1_titles = [
    "CHAPTER 1 — INTRODUCTION",
    "1.1 Motivation and Context",
    "1.2 Problem Statement",
    "1.3 Objectives and Contributions",
    "1.4 Scope and Report Organisation",
]
for index, (title, body) in enumerate(zip(chapter_1_titles, chapter_pages(chapters[1], chapter_1_titles)), 1):
    add_page(title, body, str(index))


# Chapter 2 — requirements and supporting system software.
hardware_rows = [
    ["Processor", "Dual-core x86-64, 2.0 GHz", "Quad-core / Apple silicon, 2.5 GHz+"],
    ["Memory", "4 GB RAM", "16 GB RAM for local model use"],
    ["Storage", "2 GB free", "20 GB SSD for model weights and data"],
    ["Graphics", "Not required", "Optional GPU with 6 GB VRAM"],
    ["Display", "1366 × 768", "1920 × 1080 or higher"],
    ["Network", "Loopback for local use", "100 Mbps LAN for shared use"],
]
add_page(
    "CHAPTER 2 — WORKING ENVIRONMENT",
    p('MailMind AI has a server environment for the analytical service, database and optional local language model, and a client environment consisting of a modern desktop browser. The core text pipeline is lightweight; local generative inference is the principal hardware demand.')
    + '<h3>2.1 Hardware Requirement</h3>'
    + table(["Component", "Minimum", "Recommended"], hardware_rows)
    + p('The primary design target is a desktop or laptop. Dense analytical tables and split visualisations remain responsive on narrower screens but are optimised for the space and precision of a full desktop viewport.'),
    "6",
)

software_rows = [
    ["Presentation", "React 19 + TypeScript", "Strict, component-based interface"],
    ["Build and styling", "Vite + Tailwind CSS v4", "Development, bundling and design tokens"],
    ["Server state", "TanStack Query", "Caching, mutations and invalidation"],
    ["Application service", "FastAPI + Uvicorn", "Validated asynchronous REST API"],
    ["Schema", "Pydantic v2", "Request and response enforcement"],
    ["Database", "MongoDB + Motor", "Asynchronous document persistence"],
    ["Generative AI", "Ollama", "Optional local reply generation"],
    ["Testing", "Playwright + HTTP checks", "Browser and API verification"],
]
add_page(
    "2.2 Software Requirement",
    table(["Layer", "Technology", "Purpose"], software_rows)
    + p('The frontend and backend communicate only through relative /api routes. Each server schema has a manually maintained TypeScript counterpart, and a strict type-checking gate detects drift across that boundary.'),
    "7",
)

chapter_2_text = chapter_pages(chapters[2], ["2.3 System Software"], 3000)[0]
add_page("2.3 System Software", chapter_2_text, "8")


# Chapter 3 — five condensed analysis pages.
chapter_3_titles = [
    "CHAPTER 3 — SYSTEM ANALYSIS",
    "3.1 Feasibility Study",
    "3.2 Existing System and Drawbacks",
    "3.3 Proposed System and Benefits",
    "3.4 Scope, Assumptions and Limitations",
]
for offset, (title, body) in enumerate(zip(chapter_3_titles, chapter_pages(chapters[3], chapter_3_titles)), 9):
    add_page(title, body, str(offset))


# Chapter 4 — architecture and design artefacts.
add_page(
    "CHAPTER 4 — SYSTEM DESIGN",
    p('MailMind AI follows a three-tier architecture that keeps interface, analytical logic and persistence separate. An optional local model service attaches to the application tier; its failure cannot prevent the deterministic analytical core from completing.')
    + diagram([
        'PRESENTATION TIER — React 19 · TypeScript · Vite',
        'Landing · Dashboard · Analyze · Security · Model · Dataset · EDA',
        '                         ↓ HTTPS / JSON over /api',
        'APPLICATION TIER — FastAPI · Pydantic · NLP · Feature Engineering',
        'Classification · Security Scan · Priority · Extraction · Generation',
        '                  ↙                               ↘',
        'DATA TIER — MongoDB                    LOCAL LLM — Ollama (optional)',
        'emails · feedback                      deterministic fallback',
    ])
    + '<h3>4.1 Architectural Rules</h3>'
    + bullets([
        'Every backend route is registered on one router under the /api prefix.',
        'Every client request uses the typed relative-path fetch layer.',
        'Every Pydantic response model has a hand-written TypeScript interface.',
        'The original email text is preserved so evidence can be verified exactly.',
    ]),
    "14",
)

add_page(
    "4.2 Data Flow Design",
    '<h3>Level 0 — Context Diagram</h3>'
    + diagram([
        'USER', '  │ submits sender, subject and body', '  ▼', 'MAILMIND AI PLATFORM',
        '  │ returns verdict, evidence, category, priority, summary and draft', '  ▼',
        'ANALYSIS CORPUS (MongoDB)',
    ])
    + p('The user is the only external actor. No mailbox credential is collected and no message is sent. The platform analyses only content the user explicitly submits and persists the structured result for aggregate analysis.')
    + '<h3>Data Contracts</h3>'
    + bullets([
        'Input: sender identity, subject, body and optional reply tone.',
        'Output: safety verdict, security scores, evidence, category, priority, intent, actions and recommendation.',
        'Persistence: one complete analysis document plus optional correction records.',
    ]),
    "15",
)

add_page(
    "4.3 Processing Pipeline",
    diagram([
        'RAW EMAIL', '↓', 'CLEANING AND NORMALISATION', '↓', 'NLP TOKENISATION', '↓',
        'FEATURE ENGINEERING', '↓', 'CATEGORY · SECURITY · PRIORITY', '↓',
        'FACT AND EVIDENCE EXTRACTION', '↓', 'SAFE VERDICT?',
        'YES → LOCAL LLM / FALLBACK DRAFT     NO → SUPPRESS REPLY', '↓',
        'VALIDATE · PERSIST · RETURN FINAL INTELLIGENCE',
    ])
    + p('The staged design makes every transformation independently testable and localises failure. The generative stage receives a structured fact set rather than unconstrained prose, reducing invented dates, venues and commitments. Evidence quotations are rechecked against the original body before acceptance.'),
    "16",
)

route_rows = [
    ["/", "Landing", "Product entry point"], ["/dashboard", "Overview", "Live corpus metrics and recent analyses"],
    ["/analyze", "Analyze", "Paste or load an email"], ["/inbox/:id", "Analysis", "Verdict, evidence, actions and reply"],
    ["/spam", "Security", "Threat matrix and flagged messages"], ["/model-insights", "Model Insights", "Reference evaluation and pipeline"],
    ["/dataset", "Dataset", "Quality, features and row preview"], ["/eda", "EDA", "Distributions and frequency analysis"],
]
add_page(
    "4.4 Interface Design",
    p('A persistent desktop shell contains a collapsible sidebar, breadcrumb top bar and main content area. The dark-first visual system uses near-black surfaces, charcoal panels, electric cyan and restrained violet. A command palette provides keyboard navigation, while reduced-motion preferences suppress decorative movement.')
    + table(["Route", "View", "Purpose"], route_rows, compact=True)
    + p('Data-rich tables, dividers and open analytical regions are used instead of a uniform grid of cards. Every risk colour is paired with text, and all core operations remain keyboard accessible.'),
    "17",
)

api_rows = [
    ["POST /api/analysis", "Analyse and persist an email"], ["GET /api/emails/{id}", "Read one analysis"],
    ["POST /api/emails/{id}/reply", "Regenerate a safe reply"], ["POST /api/feedback", "Store or undo a correction"],
    ["GET /api/overview", "Aggregate dashboard data"], ["GET /api/security", "Security totals and matrix"],
    ["GET /api/dataset", "Quality and feature statistics"], ["GET /api/eda", "Exploratory distributions"],
    ["GET /api/model-insights", "Reference model information"], ["GET /api/ai-status", "Local model availability"],
]
add_page(
    "4.5 REST Interface Specification",
    table(["Method and path", "Response purpose"], api_rows)
    + p('Malformed request bodies are rejected at the API boundary with field-level validation. Unknown identifiers return a handled 404. The frontend never constructs an absolute backend URL; deployment host details remain outside application code.'),
    "18",
)

field_rows = [
    ["Identity", "id, sender, sender_email, subject, body, preview"],
    ["Classification", "category, category_confidence, priority, verdict, spam_status"],
    ["Security", "spam_probability, phishing_risk, phishing_score, indicators, evidence"],
    ["Understanding", "reason, summary, intent, actions, key_information, entities"],
    ["Recommendation", "recommended_action, recommendation_text, generated_response"],
    ["Governance", "engine, confidence, low_content, correction, model_version, created_at"],
]
add_page(
    "4.6 Database Design",
    p('The emails collection stores one self-contained document per analysis. The feedback collection stores corrections with the original and corrected labels. Application-generated UUID strings are used instead of database object identifiers so routes do not expose persistence internals.')
    + table(["Group", "Core fields"], field_rows)
    + '<h3>Feedback Collection</h3>'
    + p('Each feedback record contains a UUID, analysis identifier, correctness flag, corrected verdict, optional corrected category, undo flag and server-anchored timestamp. This produces an auditable labelled set for future supervised learning.'),
    "19",
)

add_page(
    "4.7 Non-Functional Design",
    bullets([
        'Performance — corpus-level work is performed by server aggregations; charts receive pre-aggregated values.',
        'Accessibility — keyboard operation, visible focus, text-backed status, readable contrast and reduced-motion support.',
        'Resilience — Ollama failure changes reply provenance to builtin but does not fail analysis.',
        'Privacy — no mailbox credentials, no automatic sending and local model inference where configured.',
        'Maintainability — models, routers, pages and shared visual components have explicit responsibilities.',
        'Scientific honesty — live corpus values and illustrative model metrics are clearly distinguished.',
    ])
    + p('These constraints were treated as architecture rather than presentation details. In particular, safety-gated generation and verifiable evidence are enforced in backend control flow and cannot be bypassed by the interface.'),
    "20",
)


# Chapter 5 — nine implementation-focused pages.
chapter_5_text = chapter_pages(
    chapters[5],
    ["CHAPTER 5 — PROJECT DESCRIPTION", "5.2 Module Description", "5.3 Implementation", "5.4 Maintenance"],
    2300,
)
add_page("CHAPTER 5 — PROJECT DESCRIPTION", chapter_5_text[0], "21")
add_page("5.2 Analytical Modules", chapter_5_text[1], "22")

module_rows = [
    ["Ingestion", "Raw submission", "Normalised text and preview"],
    ["NLP/features", "Normalised text", "Tokens and feature vector"],
    ["Category", "Text and features", "Category and confidence"],
    ["Security", "Text, sender, features", "Indicators, evidence and verdict"],
    ["Priority", "Signals and verdict", "Priority and influencing factors"],
    ["Generation", "Facts, verdict and tone", "Draft and engine provenance"],
    ["Analytics", "Stored corpus", "Aggregates and visualisations"],
    ["Feedback", "User correction", "Updated label and feedback record"],
]
add_page("5.2.1 Module Responsibility Matrix", table(["Module", "Input", "Output"], module_rows), "23")

feature_rows = [
    ["Body/subject length", "Character count", "Corpus distributions"],
    ["Link count", "HTTP scheme occurrences", "Suspicious-link signal"],
    ["Special characters", "Promotional character set", "Spam and EDA"],
    ["Markup presence", "HTML tag detection", "HTML frequency"],
    ["Capitalisation", "Upper-case / total letters", "Urgency signal"],
    ["Token frequency", "Stop-word-filtered counts", "Words and category evidence"],
    ["Credential terms", "Credential lexicon matches", "Hard phishing constraint"],
    ["Financial terms", "Payment lexicon matches", "Financial-risk indicator"],
    ["Domain consistency", "Sender vs claimed brand", "Mismatch indicator"],
]
add_page("5.3.1 Feature Engineering", table(["Feature", "Computation", "Use"], feature_rows), "24")

security_rows = [
    ["Credential request", "Password, OTP, PIN or bank detail", "Precludes safe verdict"],
    ["Suspicious URL", "Obfuscated or inconsistent host", "Strong phishing weight"],
    ["Brand mismatch", "Sender contradicts claimed organisation", "Precludes safe verdict"],
    ["Urgency", "Threat, countdown or closure language", "Raises risk and priority"],
    ["Financial request", "Fee, transfer or payment confirmation", "Phishing weight"],
    ["Attachment", "Unexpected download reference", "Review signal"],
    ["Prize pattern", "Unsolicited winnings or inheritance", "Strong spam weight"],
]
add_page("5.3.2 Security Indicators", table(["Indicator", "Detection", "Effect"], security_rows), "25")

add_page(
    "5.3.3 Classification and Priority",
    p('Category classification uses weighted indicative term sets. Subject matches carry greater weight than body matches, and the margin between the best and second-best categories becomes a confidence value. The approach is intentionally inspectable: a low-margin decision is reported as low confidence rather than disguised as certainty.')
    + p('Priority follows an ordered cascade. Dangerous messages or deadlines within twenty-four hours are critical. Dated commitments, urgency in the subject and career requests requiring confirmation are high. Direct requests without deadlines are medium; passive correspondence is low or informational.')
    + p('The explainability layer ranks the actual rules and signals that contributed to a decision. The interface calls these “model influencing factors” and does not describe them as SHAP values because no SHAP estimator is executed in the delivered application.')
    + '<div class="callout"><strong>Safety invariant</strong><br>A credential, payment or identity-verification solicitation cannot be assigned a safe verdict, regardless of the remaining score.</div>',
    "26",
)

add_page(
    "5.3.4 Information Extraction and Generation",
    p('Dates, times, monetary amounts, deadlines, venues, organisations, hyperlinks, questions and explicit requests are extracted before generation. The local model receives this fact set, the verdict, category and desired tone under a restrictive system instruction that prohibits invented facts and commitments.')
    + p('The model response is parsed as JSON and validated against the same schema used by the API. Evidence is rechecked against the source. Transport, parse, validation or evidence failure activates a deterministic category-aware fallback. The engine field records whether Ollama or the builtin generator produced the text.')
    + p('Generation is skipped entirely for suspicious and dangerous messages. Instead, the interface recommends ignoring, reporting or verifying the sender through an independent channel. The application drafts but never transmits email; the human remains responsible for review and use.')
    + diagram(['EXTRACT FACTS → APPLY SAFETY GATE → GENERATE OR SUPPRESS', '↓', 'VALIDATE SCHEMA → VERIFY EVIDENCE → STORE PROVENANCE']),
    "27",
)

add_page(
    "5.3.5 Analytics and Presentation",
    p('Each analytical page has one aggregation endpoint. The overview reports corpus size, security and priority totals, health indicators and distributions. The security endpoint cross-tabulates spam score and phishing risk into four threat-matrix quadrants and ranks actual indicator frequency. The dataset endpoint publishes quality checks, feature summaries and a row preview. The EDA endpoint computes class balance, length bins, token counts and signal frequencies.')
    + p('All operational counts and distributions are derived from stored analyses at request time. The Model Insights comparison remains a clearly labelled reference evaluation and is not represented as the output of a live training run.')
    + p('On the client, TanStack Query owns server state. Mutations invalidate only affected keys. Loading regions use skeletons, errors use recoverable messages and empty states direct the user to the Analyze page. Stable test identifiers make the delivered interface automatable without test-only components.')
    + p('The GlowCursor effect is lazy, pointer-transparent and disabled for reduced motion and touch-class pointers, protecting both accessibility and interaction performance.'),
    "28",
)

add_page("5.4 Maintenance", chapter_5_text[3], "29")


# Chapter 6 — four concise testing pages.
testing_intro = chapter_pages(chapters[6], ["CHAPTER 6 — SYSTEM TESTING"], 3000)[0]
add_page("CHAPTER 6 — SYSTEM TESTING", testing_intro, "30")

test_rows_1 = [
    ["U01", "Credential request", "Indicator and exact quotation", "Pass"],
    ["U02", "Urgency pattern", "Risk and priority raised", "Pass"],
    ["U03", "Two hyperlinks", "Link count = 2", "Pass"],
    ["U04", "Clean project update", "Safe; no indicators", "Pass"],
    ["U05", "Date and time", "Both extracted verbatim", "Pass"],
    ["U06", "Interview invitation", "Career category", "Pass"],
    ["I01", "POST /api/analysis", "Complete analysis schema", "Pass"],
    ["I02", "Unknown email id", "Handled 404", "Pass"],
    ["I03", "Security/dataset/EDA", "Complete aggregate schemas", "Pass"],
    ["I04", "Reply regeneration", "Requested tone and engine", "Pass"],
]
add_page("6.1 Unit and Integration Test Results", table(["ID", "Case", "Expected", "Result"], test_rows_1, compact=True), "31")

test_rows_2 = [
    ["E01", "Landing to workspace", "Live overview renders", "Pass"],
    ["E02", "Genuine interview email", "Safe, Career, actions and draft", "Pass"],
    ["E03", "Credential phishing", "Dangerous; reply suppressed", "Pass"],
    ["E04", "Switch tone", "Grounded draft regenerated", "Pass"],
    ["E05", "Correction and undo", "Both states persisted", "Pass"],
    ["E06", "Threat quadrant filter", "Flagged table filters", "Pass"],
    ["E07", "Dataset label filter", "Matching rows only", "Pass"],
    ["E08", "Console/network audit", "No errors or failed requests", "Pass"],
]
add_page("6.2 End-to-End Test Results", table(["ID", "Journey", "Expected", "Result"], test_rows_2), "32")

test_rows_3 = [
    ["N01", "Empty/short body", "Low-content guidance", "Pass"],
    ["N02", "8,000-character body", "Completes without overflow", "Pass"],
    ["N03", "Link-only message", "Non-safe verdict", "Pass"],
    ["N04", "Ollama unavailable", "Builtin fallback", "Pass"],
    ["N05", "Malformed payload", "Field-level 422", "Pass"],
    ["N06", "Legacy label", "Tolerant normalisation", "Pass"],
    ["N07", "Empty corpus", "Instructive empty states", "Pass"],
    ["N08", "Reduced motion", "Decorative motion disabled", "Pass"],
]
add_page(
    "6.3 Negative, Boundary and Resilience Tests",
    table(["ID", "Condition", "Expected", "Result"], test_rows_3)
    + p('All recorded cases passed against the delivered build. Results are bounded by two declared limitations: the model comparison is a labelled reference evaluation, and the working corpus is user-submitted rather than a random sample of global email.'),
    "33",
)


# Chapter 7 — conclusion and future work.
chapter_7_pages = chapter_pages(chapters[7], ["CHAPTER 7 — CONCLUSION", "7.2 Future Enhancement"], 3000)
add_page("CHAPTER 7 — CONCLUSION", chapter_7_pages[0], "34")
add_page("7.2 Future Enhancement", chapter_7_pages[1], "35")


# Chapter 8 — five screenshot pages and one compact technical appendix.
shot_pairs = [
    ("01_landing.png", "Figure 8.1(a) Landing page", "02_dashboard.png", "Figure 8.1(b) Intelligence overview dashboard"),
    ("03_analyze.png", "Figure 8.2(a) Analyze Email workspace", "04_email_analysis.png", "Figure 8.2(b) Verdict and evidence view"),
    ("05_email_analysis_reply.png", "Figure 8.3(a) Actions and tone-switchable reply", "06_spam_security.png", "Figure 8.3(b) Spam and Security Centre"),
    ("07_model_insights.png", "Figure 8.4(a) Model Insights", "08_dataset.png", "Figure 8.4(b) Dataset Explorer"),
    ("09_eda.png", "Figure 8.5(a) EDA class balance and top words", "10_eda_lower.png", "Figure 8.5(b) EDA distributions and signals"),
]
for page_no, pair in enumerate(shot_pairs, 36):
    add_page("CHAPTER 8 — APPENDIX" if page_no == 36 else "8.1 Application Screenshots", figure(pair[0], pair[1]) + figure(pair[2], pair[3]), str(page_no), "screenshots")

data_rows = [
    ["verdict", "safe | suspicious | dangerous", "Safety assessment"],
    ["category", "enumerated string", "Semantic email class"],
    ["priority", "five levels", "Assigned urgency"],
    ["spam_probability", "0–100 integer", "Aggregate spam score"],
    ["phishing_score", "0–100 integer", "Supporting phishing signal"],
    ["evidence", "array", "Exact quotations and reasons"],
    ["action_items", "array", "Tasks with optional deadlines"],
    ["generated_response", "string or null", "Safe-message draft only"],
    ["engine", "ollama | builtin", "Draft provenance"],
    ["user_correction", "nullable label", "Human feedback"],
]
code = esc('''@router.post("/analysis", response_model=EmailRecord)\nasync def analyze_email(payload: AnalyzeRequest):\n    result = run_pipeline(payload)\n    await db.emails.insert_one(result.model_dump())\n    return result\n\nconst record = await apiPost<EmailRecord>("/analysis", payload);''')
add_page(
    "8.2 Coding and Condensed Data Dictionary",
    '<h3>Representative typed boundary</h3><pre>' + code + '</pre>'
    + '<h3>Table 8.1 Core analysis fields</h3>'
    + table(["Field", "Constraint", "Meaning"], data_rows, compact=True)
    + p('Complete source listings and the full data dictionary remain in the accompanying project archive. This shortened print edition retains the boundary pattern and the fields required to interpret the screenshots and test results.'),
    "41",
)


# Chapter 9 — references over the final two pages.
references = [
    'Sahami, M., Dumais, S., Heckerman, D. and Horvitz, E. (1998), “A Bayesian Approach to Filtering Junk E-Mail”, AAAI Workshop on Learning for Text Categorization.',
    'Androutsopoulos, I. et al. (2000), “An Experimental Comparison of Naive Bayesian and Keyword-Based Anti-Spam Filtering”, SIGIR.',
    'Metsis, V., Androutsopoulos, I. and Paliouras, G. (2006), “Spam Filtering with Naive Bayes”, CEAS.',
    'Fette, I., Sadeh, N. and Tomasic, A. (2007), “Learning to Detect Phishing Emails”, WWW.',
    'Chandrasekaran, M., Narayanan, K. and Upadhyaya, S. (2006), “Phishing Email Detection Based on Structural Properties”.',
    'Ribeiro, M. T., Singh, S. and Guestrin, C. (2016), “Why Should I Trust You? Explaining the Predictions of Any Classifier”, KDD.',
    'Lundberg, S. M. and Lee, S.-I. (2017), “A Unified Approach to Interpreting Model Predictions”, NeurIPS.',
    'Vaswani, A. et al. (2017), “Attention Is All You Need”, NeurIPS.',
    'Devlin, J. et al. (2019), “BERT: Pre-training of Deep Bidirectional Transformers for Language Understanding”, NAACL-HLT.',
    'Salton, G. and Buckley, C. (1988), “Term-Weighting Approaches in Automatic Text Retrieval”, Information Processing and Management.',
    'Bird, S., Klein, E. and Loper, E. (2009), Natural Language Processing with Python, O’Reilly.',
    'Jurafsky, D. and Martin, J. H. (2024), Speech and Language Processing, 3rd edition draft.',
    'Géron, A. (2022), Hands-On Machine Learning with Scikit-Learn, Keras and TensorFlow, 3rd edition, O’Reilly.',
    'McKinney, W. (2022), Python for Data Analysis, 3rd edition, O’Reilly.',
    'Tukey, J. W. (1977), Exploratory Data Analysis, Addison-Wesley.',
    'Wickham, H. (2014), “Tidy Data”, Journal of Statistical Software, 59(10).',
    'Molnar, C. (2022), Interpretable Machine Learning, 2nd edition.',
    'FastAPI Documentation, https://fastapi.tiangolo.com, accessed 2026.',
    'Pydantic Documentation, https://docs.pydantic.dev, accessed 2026.',
    'MongoDB Manual and Motor Documentation, https://mongodb.com/docs, accessed 2026.',
    'React Documentation, https://react.dev, accessed 2026.',
    'TypeScript Handbook, https://typescriptlang.org/docs, accessed 2026.',
    'Vite Documentation, https://vite.dev, accessed 2026.',
    'Tailwind CSS Documentation, https://tailwindcss.com/docs, accessed 2026.',
    'TanStack Query Documentation, https://tanstack.com/query, accessed 2026.',
    'Ollama Documentation, https://ollama.com, accessed 2026.',
    'Playwright Documentation, https://playwright.dev, accessed 2026.',
    'World Wide Web Consortium (2023), Web Content Accessibility Guidelines 2.2.',
    'Anti-Phishing Working Group, Phishing Activity Trends Reports, accessed 2026.',
    'Verizon (2024), Data Breach Investigations Report.',
]
for split_index, subset in enumerate((references[:15], references[15:]), 42):
    body = '<ol class="references" start="{}">'.format(1 if split_index == 42 else 16)
    body += "".join(f"<li>{esc(reference)}</li>" for reference in subset) + "</ol>"
    add_page("CHAPTER 9 — BIBLIOGRAPHY AND REFERENCES" if split_index == 42 else "9.1 References (continued)", body, str(split_index))


if len(pages) != 50:
    raise RuntimeError(f"Expected 50 authored pages, found {len(pages)}")


css = r"""
@page { size: A4; margin: 0; }
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; background: #eee; }
body { font-family: "Times New Roman", "Liberation Serif", serif; color: #111; }
.page {
  width: 210mm; height: 296.8mm; padding: 23mm 22mm 19mm 31mm;
  background: white; position: relative; overflow: hidden; break-after: page;
  page-break-after: always;
}
.page:last-child { break-after: auto; page-break-after: auto; }
main { height: 246mm; overflow: hidden; }
h1 { margin: 0 0 7mm; text-align: center; font-size: 14pt; line-height: 1.2; font-weight: 700; }
h2 { margin: 9mm 0; text-align: center; font-size: 14pt; }
h3 { margin: 4mm 0 2mm; font-size: 12pt; line-height: 1.25; }
p { margin: 0 0 2.4mm; font-size: 11.5pt; line-height: 1.43; text-align: justify; }
.keywords { font-style: italic; }
ul { margin: 2mm 0 3mm 6mm; padding-left: 5mm; }
li, .bullet-line { font-size: 11.3pt; line-height: 1.38; text-align: justify; margin: 0 0 1.6mm; }
.bullet-line { padding-left: 4mm; text-indent: -4mm; }
footer { position: absolute; left: 31mm; right: 22mm; bottom: 9mm; text-align: center; font-size: 10pt; }
table { width: 100%; border-collapse: collapse; margin: 3mm 0 5mm; table-layout: fixed; }
th, td { border: 0.35mm solid #222; padding: 2.1mm; font-size: 9.7pt; line-height: 1.24; vertical-align: top; }
th { font-weight: 700; text-align: center; background: #ececec; }
table.compact th, table.compact td { font-size: 8.7pt; padding: 1.5mm; line-height: 1.17; }
.cover { padding-top: 20mm; text-align: center; }
.cover main { height: 260mm; }
.cover-kicker { font-size: 14pt; font-weight: bold; letter-spacing: 0.5mm; margin-bottom: 13mm; }
.cover-title { font-size: 22pt; font-weight: 700; margin-bottom: 4mm; }
.cover-subtitle { font-size: 13pt; line-height: 1.4; font-weight: 700; margin: 0 auto 13mm; max-width: 145mm; }
.cover-block { font-size: 12pt; line-height: 1.55; margin: 7mm 0; }
.cover-institute { font-size: 14pt; font-weight: 700; line-height: 1.55; margin-top: 13mm; }
.cover-institute span { font-size: 12pt; font-weight: 400; }
.institution { text-align: center; font-size: 14pt; line-height: 1.45; font-weight: 700; }
.institution span { font-size: 12pt; }
.signature-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 15mm; margin: 28mm 0; font-size: 11.5pt; line-height: 1.45; }
.signature-grid.bottom { margin-top: 32mm; }
.student-sign { text-align: right; font-weight: 700; margin-top: 25mm; }
.diagram { border: 0.35mm solid #333; background: #f7f7f7; padding: 6mm; margin: 5mm 0; font-family: "Courier New", monospace; font-size: 9.5pt; line-height: 1.35; white-space: nowrap; text-align: center; }
.callout { border-left: 1.2mm solid #222; background: #f1f1f1; padding: 4mm 5mm; margin: 6mm 0; font-size: 11.5pt; line-height: 1.4; }
.screen { margin: 0 0 6mm; text-align: center; }
.screen img { max-width: 100%; height: 82mm; object-fit: contain; border: 0.35mm solid #555; }
.screen figcaption { margin-top: 1.5mm; font-size: 9.5pt; font-style: italic; }
.screenshots h1 { margin-bottom: 4mm; }
pre { border: 0.35mm solid #555; background: #f4f4f4; padding: 4mm; font: 8.5pt/1.28 "Courier New", monospace; white-space: pre-wrap; }
.references { margin: 0; padding-left: 7mm; }
.references li { font-size: 10.7pt; line-height: 1.34; margin-bottom: 2.5mm; }
@media print { html, body { background: white; } .page { margin: 0; } }
"""

document_html = (
    '<!doctype html><html><head><meta charset="utf-8">'
    '<meta name="author" content="MailMind AI Capstone Project">'
    '<meta name="description" content="50-page print-ready MSc Applied Data Science capstone report for MailMind AI">'
    f"<style>{css}</style></head><body>{''.join(pages)}</body></html>"
)
HTML_OUT.write_text(document_html, encoding="utf-8")

subprocess.run(
    [
        "/root/bin/chromium",
        "--headless=new",
        "--no-sandbox",
        "--disable-gpu",
        "--disable-dev-shm-usage",
        "--allow-file-access-from-files",
        "--no-pdf-header-footer",
        f"--print-to-pdf={PDF_OUT}",
        HTML_OUT.as_uri(),
    ],
    check=True,
    capture_output=True,
    text=True,
)

pdf_bytes = PDF_OUT.read_bytes()
page_count = len(re.findall(rb"/Type\s*/Page\b", pdf_bytes))
if page_count != 50:
    raise RuntimeError(f"Chromium produced {page_count} PDF pages instead of 50")

print(f"Created {PDF_OUT} ({page_count} A4 pages, {PDF_OUT.stat().st_size:,} bytes)")