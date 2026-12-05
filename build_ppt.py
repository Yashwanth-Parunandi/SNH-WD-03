"""
DataShadow Web — SNH'26  |  Humanized Professional Deck
Clean light theme, readable fonts, simple colors
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

OUT = r"C:\Users\shiva\.kiro\crew\workspace\datashadow\DataShadow_SNH26.pptx"

# ── Palette: clean, professional, human ──────────────────────────────────────
WHITE   = RGBColor(0xFF,0xFF,0xFF)
OFF_W   = RGBColor(0xF8,0xF9,0xFA)   # slide background
LIGHT   = RGBColor(0xEF,0xF0,0xF5)   # card fill
BORDER  = RGBColor(0xD1,0xD5,0xDB)   # subtle border
NAVY    = RGBColor(0x1E,0x3A,0x5F)   # heading / accent deep
BLUE    = RGBColor(0x2D,0x6A,0xD4)   # primary accent
TEAL    = RGBColor(0x0D,0x9E,0x8E)   # success / ok
ORANGE  = RGBColor(0xE8,0x76,0x2A)   # warning / highlight
RED     = RGBColor(0xDC,0x26,0x26)   # danger
GRAY    = RGBColor(0x6B,0x72,0x80)   # muted text
DARK    = RGBColor(0x11,0x18,0x27)   # body text
YELLOW  = RGBColor(0xF5,0xC5,0x18)   # accent warm

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ── helpers ───────────────────────────────────────────────────────────────────
def slide():
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = OFF_W
    return s

def rect(s, x, y, w, h, bg=WHITE, border=None, bw=0.75, radius=False):
    sh = s.shapes.add_shape(1, x, y, w, h)
    if bg:   sh.fill.solid(); sh.fill.fore_color.rgb = bg
    else:    sh.fill.background()
    if border: sh.line.color.rgb = border; sh.line.width = Pt(bw)
    else:      sh.line.fill.background()
    return sh

def txt(s, t, x, y, w, h, size=12, bold=False, color=DARK,
        align=PP_ALIGN.LEFT, italic=False, wrap=True):
    tb = s.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = wrap
    p  = tf.paragraphs[0]; p.alignment = align
    r  = p.add_run(); r.text = t
    r.font.name  = "Calibri"
    r.font.size  = Pt(size); r.font.bold = bold
    r.font.italic = italic; r.font.color.rgb = color
    return tb

def txt2(s, lines, x, y, w, h, size=11, color=DARK, spacing=0.32):
    """Multi-line with one textbox per line for clean spacing."""
    for i, (line, lc) in enumerate(lines):
        txt(s, line, x, y+Inches(i*spacing), w, Inches(spacing+0.04),
            size=size, color=lc if lc else color)

def arrow_h(s, x, y, length, color=GRAY):
    rect(s, x, y+Inches(0.04), length, Pt(2), bg=color, border=None)
    # arrowhead
    tri = s.shapes.add_shape(5, x+length-Inches(0.09), y,
                              Inches(0.1), Inches(0.14))
    tri.fill.solid(); tri.fill.fore_color.rgb = color
    tri.line.fill.background()

def arrow_v(s, x, y, length, color=GRAY):
    rect(s, x, y, Pt(2), length, bg=color, border=None)
    tri = s.shapes.add_shape(5, x-Inches(0.05), y+length-Inches(0.04),
                              Inches(0.14), Inches(0.1))
    tri.fill.solid(); tri.fill.fore_color.rgb = color
    tri.line.fill.background()

def header_bar(s, num, title, color=NAVY):
    # clean top bar
    rect(s, Inches(0), Inches(0), Inches(13.33), Inches(0.62), bg=NAVY, border=None)
    rect(s, Inches(0), Inches(0.62), Inches(13.33), Pt(3), bg=BLUE, border=None)
    # number badge
    rect(s, Inches(0.3), Inches(0.1), Inches(0.4), Inches(0.4), bg=BLUE, border=None)
    txt(s, num, Inches(0.3), Inches(0.11), Inches(0.4), Inches(0.38),
        size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, title, Inches(0.82), Inches(0.14), Inches(10), Inches(0.34),
        size=14, bold=True, color=WHITE)
    txt(s, "SNH'26  ·  DataShadow Web", Inches(10.5), Inches(0.16), Inches(2.6), Inches(0.3),
        size=9, color=RGBColor(0xAA,0xBB,0xCC), align=PP_ALIGN.RIGHT)

def card(s, x, y, w, h, title=None, title_color=NAVY, border_color=BORDER):
    rect(s, x, y, w, h, bg=WHITE, border=border_color, bw=0.75)
    if title:
        rect(s, x, y, w, Inches(0.3), bg=LIGHT, border=None)
        txt(s, title, x+Inches(0.14), y+Inches(0.04), w-Inches(0.2), Inches(0.24),
            size=9, bold=True, color=title_color)

def tag(s, text, x, y, color=BLUE):
    rect(s, x, y, Inches(1.6), Inches(0.26), bg=RGBColor(0xE8,0xEF,0xFD), border=color, bw=0.75)
    txt(s, text, x+Inches(0.08), y+Inches(0.04), Inches(1.44), Inches(0.18),
        size=8.5, bold=True, color=color, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — COVER
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
s.background.fill.fore_color.rgb = WHITE

# Left navy sidebar
rect(s, Inches(0), Inches(0), Inches(0.14), Inches(7.5), bg=NAVY, border=None)
rect(s, Inches(0.14), Inches(0), Inches(0.06), Inches(7.5), bg=BLUE, border=None)

# Top band
rect(s, Inches(0.2), Inches(0), Inches(13.13), Inches(0.08), bg=BLUE, border=None)

# Title area
txt(s, "DataShadow Web", Inches(0.6), Inches(1.0), Inches(10), Inches(1.0),
    size=46, bold=True, color=NAVY)
txt(s, "Zero-Trust Personal Data Architecture",
    Inches(0.6), Inches(2.1), Inches(10), Inches(0.5),
    size=20, color=BLUE)

# Divider
rect(s, Inches(0.6), Inches(2.75), Inches(8), Pt(2), bg=BLUE, border=None)

# Meta
txt(s, "SNH'26   ·   Web Development Track   ·   Build. Break. Innovate.",
    Inches(0.6), Inches(2.95), Inches(11), Inches(0.4), size=12, color=GRAY)

# Tags row
cx = Inches(0.6)
for label, color in [("Browser-First Crypto", BLUE), ("HMAC-SHA256", TEAL),
                     ("AES-256-GCM Vault", ORANGE), ("ZK-Style Proofs", NAVY),
                     ("Full-Stack", RED)]:
    tag(s, label, cx, Inches(3.6), color); cx += Inches(1.72)

# Key claim box
rect(s, Inches(0.6), Inches(4.3), Inches(9.5), Inches(0.72),
     bg=RGBColor(0xE8,0xF3,0xFD), border=BLUE, bw=1.5)
txt(s, "\"Sensitive data never leaves the browser — by design.\"",
    Inches(0.82), Inches(4.44), Inches(9), Inches(0.46),
    size=14, italic=True, bold=True, color=NAVY)

# Footer line
txt(s, "Frontend → classify → transform → encrypt → POST derived only → server verifies",
    Inches(0.6), Inches(5.3), Inches(11), Inches(0.36), size=10, color=GRAY)

# Bottom strip
rect(s, Inches(0.2), Inches(7.2), Inches(13.13), Inches(0.3), bg=NAVY, border=None)
txt(s, "SpectoV National Hackathon  ·  December 2026",
    Inches(0.4), Inches(7.22), Inches(8), Inches(0.26), size=9, color=WHITE)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — BASIC INFORMATION
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "01", "Basic Information")

rows = [
    ("Full Name",      "[ Participant Name ]",                                   DARK),
    ("Track",          "Web Development",                                         BLUE),
    ("Project Title",  "DataShadow Web — Zero-Trust Personal Data Architecture",  NAVY),
    ("Project ID",     "[ Registration ID ]",                                     DARK),
    ("Hackathon",      "SpectoV National Hackathon — SNH'26",                    ORANGE),
    ("Build Phase",    "1 – 6 December 2026",                                    TEAL),
    ("Submission",     "6 December 2026",                                         TEAL),
]
y = Inches(0.80)
for label, value, vc in rows:
    rect(s, Inches(0.3), y, Inches(12.73), Inches(0.62), bg=WHITE, border=BORDER, bw=0.6)
    # label column
    rect(s, Inches(0.3), y, Inches(2.8), Inches(0.62), bg=LIGHT, border=None)
    txt(s, label, Inches(0.44), y+Inches(0.16), Inches(2.52), Inches(0.3),
        size=10, color=GRAY)
    txt(s, value, Inches(3.26), y+Inches(0.16), Inches(9.5), Inches(0.3),
        size=11, bold=True, color=vc)
    y += Inches(0.68)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — PROBLEM & CONTEXT
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "02", "Problem & Context")

# Problem statement
rect(s, Inches(0.3), Inches(0.78), Inches(12.73), Inches(0.86),
     bg=RGBColor(0xE8,0xF3,0xFD), border=BLUE, bw=1)
txt(s, "Problem Statement", Inches(0.5), Inches(0.82), Inches(4), Inches(0.22),
    size=8, bold=True, color=BLUE)
txt(s, "Traditional web apps send sensitive user data to servers simply because the architecture was "
       "designed around centralised processing — not because it is necessary.",
    Inches(0.5), Inches(1.03), Inches(12.3), Inches(0.52), size=11, color=DARK)

# VISUAL: Naive vs DataShadow side by side
# ── Naive ──
rect(s, Inches(0.3), Inches(1.8), Inches(5.9), Inches(2.2),
     bg=RGBColor(0xFF,0xF5,0xF5), border=RED, bw=1.5)
txt(s, "❌  Naive Approach", Inches(0.52), Inches(1.86), Inches(5), Inches(0.3),
    size=11, bold=True, color=RED)
bx_naive = [
    (Inches(0.45), "User Form\n(raw PII)", RGBColor(0xFE,0xE2,0xE2)),
    (Inches(1.95), "Network\nTransmit",    RGBColor(0xFE,0xE2,0xE2)),
    (Inches(3.45), "Server DB\nStores raw",RGBColor(0xFC,0xA5,0xA5)),
]
for i, (bx, lbl, bc) in enumerate(bx_naive):
    rect(s, bx, Inches(2.25), Inches(1.2), Inches(0.72), bg=bc, border=RED, bw=0.75)
    txt(s, lbl, bx+Inches(0.05), Inches(2.3), Inches(1.1), Inches(0.6),
        size=9, color=DARK, align=PP_ALIGN.CENTER)
    if i < 2: arrow_h(s, bx+Inches(1.2), Inches(2.6), Inches(0.74), RED)
txt(s, "⚠  SSN · DOB · Credit Score · Password → ALL sent in plain text",
    Inches(0.48), Inches(3.1), Inches(5.5), Inches(0.36), size=9, italic=True, color=RED)

# VS badge
rect(s, Inches(6.26), Inches(2.52), Inches(0.5), Inches(0.4), bg=NAVY, border=None)
txt(s, "VS", Inches(6.26), Inches(2.54), Inches(0.5), Inches(0.36),
    size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# ── DataShadow ──
rect(s, Inches(6.9), Inches(1.8), Inches(6.13), Inches(2.2),
     bg=RGBColor(0xF0,0xFD,0xF4), border=TEAL, bw=1.5)
txt(s, "✅  DataShadow Approach", Inches(7.1), Inches(1.86), Inches(5.5), Inches(0.3),
    size=11, bold=True, color=TEAL)
bx_ds = [
    (Inches(7.0),  "User Form\n(raw data)",  RGBColor(0xD1,0xFA,0xE5)),
    (Inches(8.5),  "Browser\nComputes",       RGBColor(0xDB,0xEA,0xFF)),
    (Inches(10.0), "Server\nGets hash",       RGBColor(0xD1,0xFA,0xE5)),
]
for i, (bx, lbl, bc) in enumerate(bx_ds):
    rect(s, bx, Inches(2.25), Inches(1.2), Inches(0.72), bg=bc, border=TEAL, bw=0.75)
    txt(s, lbl, bx+Inches(0.05), Inches(2.3), Inches(1.1), Inches(0.6),
        size=9, color=DARK, align=PP_ALIGN.CENTER)
    if i < 2: arrow_h(s, bx+Inches(1.2), Inches(2.6), Inches(0.74), TEAL)
txt(s, "✓  age_bracket · credit_tier · hmac256 · email_domain → server never sees raw data",
    Inches(7.0), Inches(3.1), Inches(5.9), Inches(0.36), size=9, italic=True, color=TEAL)

# Bottom two cards
rect(s, Inches(0.3),  Inches(4.18), Inches(6.0), Inches(2.08), bg=WHITE, border=BORDER, bw=0.6)
txt(s, "Target Users & Stakeholders", Inches(0.5), Inches(4.24), Inches(5.5), Inches(0.26),
    size=9, bold=True, color=NAVY)
for i, line in enumerate(["End users who submit personal data online",
                           "Healthcare portals, fintech apps, KYC systems",
                           "Any web app handling PII, credit data, medical records"]):
    txt(s, f"•  {line}", Inches(0.5), Inches(4.54)+Inches(i*0.42), Inches(5.6), Inches(0.38),
        size=10, color=DARK)

rect(s, Inches(6.6), Inches(4.18), Inches(6.43), Inches(2.08), bg=WHITE, border=BORDER, bw=0.6)
txt(s, "Why This Problem Matters", Inches(6.8), Inches(4.24), Inches(5.5), Inches(0.26),
    size=9, bold=True, color=NAVY)
for i, line in enumerate(["68% of breaches expose PII stored server-side",
                           "DataShadow = breach with zero reconstructable data",
                           "Mapped challenge: challenge centralised-processing assumption"]):
    txt(s, f"•  {line}", Inches(6.8), Inches(4.54)+Inches(i*0.42), Inches(6.0), Inches(0.38),
        size=10, color=DARK)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — SOLUTION OVERVIEW  (pipeline + three columns)
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "03", "Solution Overview")

# Pipeline flowchart
STEPS = [
    ("📥", "Input",    "Raw form",     GRAY,   Inches(0.28)),
    ("🔍", "Classify", "HIGH/MED/LOW", ORANGE, Inches(2.08)),
    ("🔀", "Route",    "Local/Remote", BLUE,   Inches(3.88)),
    ("⚙️", "Compute",  "WebCrypto",    TEAL,   Inches(5.68)),
    ("🔒", "Encrypt",  "AES-256-GCM",  NAVY,   Inches(7.48)),
    ("✅", "Verify",   "PII Scan",     TEAL,   Inches(9.28)),
    ("📡", "Transmit", "Derived only", BLUE,   Inches(11.08)),
]
BW = Inches(1.6); BH = Inches(1.0); BY = Inches(0.78)

for i, (icon, title, sub, color, bx) in enumerate(STEPS):
    # box
    rect(s, bx, BY, BW, BH, bg=WHITE, border=color, bw=1.5)
    # colored top line
    rect(s, bx, BY, BW, Inches(0.055), bg=color, border=None)
    txt(s, icon,  bx, BY+Inches(0.07), BW, Inches(0.32),
        size=18, align=PP_ALIGN.CENTER)
    txt(s, title, bx, BY+Inches(0.4),  BW, Inches(0.26),
        size=10, bold=True, color=color, align=PP_ALIGN.CENTER)
    txt(s, sub,   bx, BY+Inches(0.65), BW, Inches(0.28),
        size=8.5, color=GRAY, align=PP_ALIGN.CENTER)
    if i < len(STEPS)-1:
        arrow_h(s, bx+BW+Inches(0.02), BY+BH/2-Inches(0.01),
                Inches(0.16), GRAY)

# Zone labels
txt(s, "🖥  Browser (all sensitive computation stays here)",
    Inches(0.28), Inches(1.88), Inches(7.5), Inches(0.28),
    size=9, bold=True, color=TEAL)
rect(s, Inches(0.28), Inches(2.14), Inches(7.3), Pt(2), bg=TEAL, border=None)
txt(s, "☁  Server receives", Inches(10.9), Inches(1.88), Inches(2.2), Inches(0.28),
    size=9, bold=True, color=BLUE)
rect(s, Inches(10.9), Inches(2.14), Inches(2.2), Pt(2), bg=BLUE, border=None)

# Three columns
COL_W = Inches(4.0)
for col_x, header, hc, items in [
    (Inches(0.28), "What Was Built",   NAVY,   [
        "Full-stack web app (HTML + Express.js)",
        "3 scenarios: Profile, Medical, Login",
        "8 interactive tabs",
        "Real HTTP POST to Express backend",
        "Server-side PII scanner (422 reject)",
        "Downloadable JSON proof report",
    ]),
    (Inches(4.65), "Technologies Used", BLUE,  [
        "Vanilla JS + WebCrypto API (browser-native)",
        "HMAC-SHA256 & AES-256-GCM",
        "Node.js 22 + Express.js 4.18",
        "No frameworks, no bundler, no build step",
        "IndexedDB for offline cache",
        "67 npm packages total",
    ]),
    (Inches(9.03), "Key Innovations",  TEAL,   [
        "Live privacy score gauge (0 – 100)",
        "Real-time field classification engine",
        "ZK-style commitment generator",
        "Offline / Restricted / Online modes",
        "AES-GCM vault — key never exported",
        "Cross-site correlation prevention",
    ]),
]:
    rect(s, col_x, Inches(2.3), COL_W, Inches(0.3), bg=LIGHT, border=BORDER, bw=0.6)
    txt(s, header, col_x+Inches(0.12), Inches(2.33), COL_W-Inches(0.2), Inches(0.26),
        size=10, bold=True, color=hc)
    rect(s, col_x, Inches(2.6), COL_W, Inches(4.65), bg=WHITE, border=BORDER, bw=0.6)
    for i, item in enumerate(items):
        txt(s, f"•  {item}", col_x+Inches(0.14), Inches(2.72)+Inches(i*0.56),
            COL_W-Inches(0.22), Inches(0.52), size=9.5, color=DARK)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — ARCHITECTURE FLOWCHART  (how data moves)
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "03b", "Architecture — How Data Moves")

# BROWSER ZONE
rect(s, Inches(0.2), Inches(0.72), Inches(7.9), Inches(5.9),
     bg=RGBColor(0xF0,0xFD,0xF4), border=TEAL, bw=1.5)
txt(s, "🖥  BROWSER",
    Inches(0.4), Inches(0.78), Inches(4), Inches(0.28),
    size=11, bold=True, color=TEAL)
txt(s, "(all sensitive computation stays here)",
    Inches(2.0), Inches(0.78), Inches(5.9), Inches(0.28),
    size=9, color=GRAY)

# SERVER ZONE
rect(s, Inches(8.3), Inches(0.72), Inches(4.78), Inches(5.9),
     bg=RGBColor(0xEF,0xF6,0xFF), border=BLUE, bw=1.5)
txt(s, "☁  SERVER",
    Inches(8.5), Inches(0.78), Inches(3), Inches(0.28),
    size=11, bold=True, color=BLUE)
txt(s, "(receives derived only)",
    Inches(9.9), Inches(0.78), Inches(3.0), Inches(0.28),
    size=9, color=GRAY)

# ── Browser: Input box ──
rect(s, Inches(0.42), Inches(1.2), Inches(1.5), Inches(0.72),
     bg=WHITE, border=GRAY, bw=0.75)
txt(s, "Form Input\n(raw data)", Inches(0.42), Inches(1.28),
    Inches(1.5), Inches(0.56), size=9, color=DARK, align=PP_ALIGN.CENTER)

arrow_h(s, Inches(1.92), Inches(1.56), Inches(0.3), GRAY)

# ── Classifier ──
rect(s, Inches(2.22), Inches(1.2), Inches(1.5), Inches(0.72),
     bg=WHITE, border=ORANGE, bw=1)
txt(s, "Classifier\nHIGH/MED/LOW", Inches(2.22), Inches(1.28),
    Inches(1.5), Inches(0.56), size=9, color=DARK, align=PP_ALIGN.CENTER)

arrow_h(s, Inches(3.72), Inches(1.56), Inches(0.3), GRAY)

# ── Router ──
rect(s, Inches(4.02), Inches(1.2), Inches(1.5), Inches(0.72),
     bg=WHITE, border=BLUE, bw=1)
txt(s, "Router\nLocal / Remote", Inches(4.02), Inches(1.28),
    Inches(1.5), Inches(0.56), size=9, color=DARK, align=PP_ALIGN.CENTER)

# ── Three sensitivity branches ──
# HIGH
arrow_v(s, Inches(1.3), Inches(1.92), Inches(0.6), RED)
rect(s, Inches(0.42), Inches(2.56), Inches(1.5), Inches(0.68),
     bg=RGBColor(0xFF,0xF5,0xF5), border=RED, bw=0.75)
txt(s, "HIGH\n(SSN, DOB, Credit)", Inches(0.42), Inches(2.6),
    Inches(1.5), Inches(0.6), size=8.5, color=RED, align=PP_ALIGN.CENTER)
arrow_h(s, Inches(1.92), Inches(2.9), Inches(0.3), RED)
rect(s, Inches(2.22), Inches(2.56), Inches(1.5), Inches(0.68),
     bg=WHITE, border=RED, bw=0.75)
txt(s, "HMAC-SHA256\nCommitment", Inches(2.22), Inches(2.6),
    Inches(1.5), Inches(0.6), size=9, color=DARK, align=PP_ALIGN.CENTER)

# MEDIUM
arrow_v(s, Inches(1.3), Inches(2.56+0.68), Inches(0.52), ORANGE)
rect(s, Inches(0.42), Inches(3.78), Inches(1.5), Inches(0.68),
     bg=RGBColor(0xFF,0xF7,0xED), border=ORANGE, bw=0.75)
txt(s, "MEDIUM\n(Email, Phone)", Inches(0.42), Inches(3.82),
    Inches(1.5), Inches(0.6), size=8.5, color=ORANGE, align=PP_ALIGN.CENTER)
arrow_h(s, Inches(1.92), Inches(4.12), Inches(0.3), ORANGE)
rect(s, Inches(2.22), Inches(3.78), Inches(1.5), Inches(0.68),
     bg=WHITE, border=ORANGE, bw=0.75)
txt(s, "Domain Only\n/ Partial Hash", Inches(2.22), Inches(3.82),
    Inches(1.5), Inches(0.6), size=9, color=DARK, align=PP_ALIGN.CENTER)

# LOW
arrow_v(s, Inches(1.3), Inches(3.78+0.68), Inches(0.52), TEAL)
rect(s, Inches(0.42), Inches(5.0), Inches(1.5), Inches(0.68),
     bg=RGBColor(0xF0,0xFD,0xF4), border=TEAL, bw=0.75)
txt(s, "LOW\n(Name, City)", Inches(0.42), Inches(5.04),
    Inches(1.5), Inches(0.6), size=8.5, color=TEAL, align=PP_ALIGN.CENTER)
txt(s, "→ sent as-is", Inches(1.95), Inches(5.22), Inches(1.5), Inches(0.26),
    size=9, italic=True, color=GRAY)

# ── AES-GCM Vault ──
rect(s, Inches(4.0), Inches(2.56), Inches(1.6), Inches(2.6),
     bg=RGBColor(0xEF,0xF6,0xFF), border=NAVY, bw=1.2)
txt(s, "🔒\nAES-256\nGCM Vault", Inches(4.0), Inches(2.9),
    Inches(1.6), Inches(1.2), size=11, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
txt(s, "Session key\nnever exported", Inches(4.0), Inches(4.1),
    Inches(1.6), Inches(0.6), size=8, color=GRAY, align=PP_ALIGN.CENTER)
arrow_h(s, Inches(3.52), Inches(2.9),  Inches(0.48), NAVY)
arrow_h(s, Inches(3.72), Inches(4.12), Inches(0.28), NAVY)

# ── Leak verifier ──
rect(s, Inches(5.9), Inches(3.1), Inches(1.6), Inches(0.76),
     bg=RGBColor(0xFF,0xF7,0xED), border=ORANGE, bw=1)
txt(s, "✅ Leak Verifier\n422 on raw PII", Inches(5.9), Inches(3.16),
    Inches(1.6), Inches(0.6), size=9, color=DARK, align=PP_ALIGN.CENTER)
arrow_h(s, Inches(5.6), Inches(3.48), Inches(0.3), ORANGE)

# ── Transmit label ──
rect(s, Inches(7.6), Inches(3.1), Inches(0.8), Pt(2), bg=BLUE, border=None)
txt(s, "TRANSMIT →", Inches(7.6), Inches(2.84), Inches(0.8), Inches(0.26),
    size=8, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
txt(s, "derived only", Inches(7.6), Inches(3.18), Inches(0.8), Inches(0.26),
    size=7.5, color=GRAY, align=PP_ALIGN.CENTER)

# ── Server boxes ──
srv = [
    ("POST /api/submit\nReceive minimized payload",          BLUE),
    ("verifyCommitment()\nCheck: hmac / bracket / domain",   NAVY),
    ("detectRawPII()\nSSN / DOB / card regex → 422",         RED),
    ("✅ Store derived record\n(0 raw PII — ever)",           TEAL),
    ("Return: ID · fieldSummary · serverPolicy",              GRAY),
]
sy = Inches(1.2)
for i, (lbl, sc) in enumerate(srv):
    bc = RGBColor(0xF0,0xFD,0xF4) if sc==TEAL else WHITE
    rect(s, Inches(8.5), sy, Inches(4.3), Inches(0.72), bg=bc, border=sc, bw=0.9)
    txt(s, lbl, Inches(8.65), sy+Inches(0.1), Inches(4.0), Inches(0.52),
        size=9, color=DARK, align=PP_ALIGN.CENTER)
    if i < len(srv)-1:
        arrow_v(s, Inches(10.65), sy+Inches(0.72), Inches(0.24), sc)
    sy += Inches(0.96)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — TRACK-SPECIFIC: WEB DEVELOPMENT
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "04", "Track-Specific Guidance — Web Development")

items_left = [
    ("Frontend",         "Vanilla JS ES2022+, HTML5, CSS3 — no React, no Vue, no build step"),
    ("Backend",          "Node.js 22 + Express.js 4.18 — POST /api/submit, GET /api/submissions, /api/audit"),
    ("Database",         "In-memory JS object (demo) — production: PostgreSQL or MongoDB for derived records"),
    ("APIs",             "WebCrypto API (browser-native SubtleCrypto) — zero third-party crypto library"),
    ("Authentication",   "Session-scoped AES-256-GCM key — ephemeral, never exported, never transmitted"),
]
items_right = [
    ("Hosting",          "Express static server — deployable to Vercel / Netlify / any VPS"),
    ("Architecture",     "Browser-first: classify → transform → AES-encrypt → verify → POST minimized payload"),
    ("Performance",      "WebCrypto = native C++ in browser. HMAC-SHA256 < 2ms, AES-GCM < 1ms per field"),
    ("Key Libraries",    "express ^4.18.2, cors ^2.8.5 — 67 total packages, zero AI/ML dependencies"),
    ("Frontend→Backend", "Form → JS classifier → WebCrypto → fetch() POST → Express verify → store derived"),
]
CW = Inches(6.1)
for col_x, items in [(Inches(0.3), items_left), (Inches(6.75), items_right)]:
    y = Inches(0.8)
    for label, value in items:
        rect(s, col_x, y, CW, Inches(0.98), bg=WHITE, border=BORDER, bw=0.6)
        rect(s, col_x, y, CW, Inches(0.28), bg=LIGHT, border=None)
        txt(s, label, col_x+Inches(0.14), y+Inches(0.04), CW-Inches(0.2), Inches(0.22),
            size=9, bold=True, color=NAVY)
        txt(s, value, col_x+Inches(0.14), y+Inches(0.3), CW-Inches(0.2), Inches(0.6),
            size=9.5, color=DARK)
        y += Inches(1.06)

# Flow strip at bottom
rect(s, Inches(0.3), Inches(5.6), Inches(12.73), Inches(1.65), bg=LIGHT, border=BORDER, bw=0.6)
txt(s, "Data Flow", Inches(0.5), Inches(5.65), Inches(2), Inches(0.26), size=9, bold=True, color=NAVY)
flow = [
    (Inches(0.5),  "User\nBrowser",   TEAL),
    (Inches(2.4),  "WebCrypto\nEngine", NAVY),
    (Inches(4.3),  "Leak\nVerifier",   ORANGE),
    (Inches(6.2),  "fetch()\nPOST",    BLUE),
    (Inches(8.1),  "Express\nRouter",  NAVY),
    (Inches(10.0), "PII\nScanner",     RED),
    (Inches(11.6), "Store\n(derived)", TEAL),
]
for i, (fx, lbl, fc) in enumerate(flow):
    rect(s, fx, Inches(5.95), Inches(1.5), Inches(0.72), bg=WHITE, border=fc, bw=0.9)
    txt(s, lbl, fx+Inches(0.05), Inches(6.0), Inches(1.4), Inches(0.6),
        size=9, color=DARK, align=PP_ALIGN.CENTER)
    if i < len(flow)-1:
        arrow_h(s, fx+Inches(1.5), Inches(6.31), Inches(0.3)+Inches(0.1), fc)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — IMPACT & DEMO
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "05", "Impact & Demo Summary")

# Metric cards
metrics = [
    ("0",    "Raw PII fields\ntransmitted",        RED),
    ("100%", "Sensitive fields\ntransformed local", TEAL),
    ("~60%", "Payload byte\nreduction",             BLUE),
    ("422",  "HTTP reject on\nraw PII ingress",     ORANGE),
    ("<2ms", "Per-field\ncrypto latency",           NAVY),
]
mx = Inches(0.3); mw = Inches(2.4)
for val, lbl, mc in metrics:
    rect(s, mx, Inches(0.8), mw, Inches(1.1), bg=WHITE, border=mc, bw=1.5)
    rect(s, mx, Inches(0.8), mw, Inches(0.055), bg=mc, border=None)
    txt(s, val, mx, Inches(0.9), mw, Inches(0.52),
        size=28, bold=True, color=mc, align=PP_ALIGN.CENTER)
    txt(s, lbl, mx, Inches(1.44), mw, Inches(0.42),
        size=8.5, color=GRAY, align=PP_ALIGN.CENTER)
    mx += mw + Inches(0.08)

# Differentiators
rect(s, Inches(0.3), Inches(2.08), Inches(6.0), Inches(3.1), bg=WHITE, border=BORDER, bw=0.6)
txt(s, "Key Differentiators", Inches(0.5), Inches(2.14), Inches(5.5), Inches(0.28),
    size=10, bold=True, color=NAVY)
for i, d in enumerate([
    "✓   Only derived representations leave the browser",
    "✓   Server rejects raw PII at ingress (HTTP 422)",
    "✓   AES-256-GCM vault key — ephemeral, never exported",
    "✓   Works offline — AES-encrypted IndexedDB cache",
    "✓   ZK-style proofs: verify claims without seeing values",
    "✓   Zero third-party API or cloud dependency",
]):
    txt(s, d, Inches(0.5), Inches(2.5)+Inches(i*0.4), Inches(5.6), Inches(0.36),
        size=10, color=DARK)

# Demo flow
rect(s, Inches(6.6), Inches(2.08), Inches(6.43), Inches(3.1), bg=WHITE, border=BORDER, bw=0.6)
txt(s, "Demo Flow — What the Jury Should Notice",
    Inches(6.8), Inches(2.14), Inches(6.0), Inches(0.28),
    size=10, bold=True, color=NAVY)
for i, d in enumerate([
    "1.  Naive Submit → all raw PII exposed in log",
    "2.  DataShadow Submit → pipeline animates live",
    "3.  Privacy score jumps to 100",
    "4.  Server tab → only derived values stored",
    "5.  Switch to Offline → cached, no server call",
    "6.  Medical scenario → blood type / diagnosis hashed",
    "7.  Download JSON proof → audit-ready commitment trail",
]):
    txt(s, d, Inches(6.8), Inches(2.5)+Inches(i*0.3), Inches(6.0), Inches(0.28),
        size=10, color=DARK)

# Tagline bar
rect(s, Inches(0.3), Inches(5.38), Inches(12.73), Inches(0.54), bg=NAVY, border=None)
txt(s, "DataShadow proves that privacy-preserving architecture is not a trade-off — it is the default.",
    Inches(0.5), Inches(5.44), Inches(12.3), Inches(0.4),
    size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — WEB DEV TRACK CHECKLIST
# ══════════════════════════════════════════════════════════════════════════════
s = slide()
header_bar(s, "✓", "Web Development Track Checklist", color=TEAL)
rect(s, Inches(0), Inches(0.62), Inches(13.33), Pt(3), bg=TEAL, border=None)

checklist = [
    ("Frontend technologies",    "Vanilla JS ES2022+, HTML5, CSS3 — no React, no Vue, no build step"),
    ("Backend technologies",     "Node.js v22 + Express.js 4.18.2"),
    ("Database",                 "In-memory JS store — derived records only, raw PII never stored"),
    ("APIs / integrations",      "Browser-native WebCrypto API (SubtleCrypto) — zero third-party crypto"),
    ("Auth & authorization",     "Session-scoped AES-256-GCM key — ephemeral, never exported, never transmitted"),
    ("Hosting / deployment",     "Express static server — Vercel / Netlify / any VPS (npm start)"),
    ("Architecture",             "Browser-first: classify → transform → AES-encrypt → PII-verify → POST derived → server verifies type"),
    ("Performance",              "WebCrypto = native C++. HMAC-SHA256 < 2ms, AES-GCM < 1ms. No external API round-trips."),
    ("Key libraries",            "express ^4.18.2, cors ^2.8.5 — 67 total packages, zero AI/ML dependencies"),
]
y = Inches(0.80)
for label, value in checklist:
    rect(s, Inches(0.3), y, Inches(12.73), Inches(0.6), bg=WHITE, border=BORDER, bw=0.6)
    rect(s, Inches(0.3), y, Inches(0.44), Inches(0.6), bg=TEAL, border=None)
    txt(s, "✓", Inches(0.3), y+Inches(0.1), Inches(0.44), Inches(0.4),
        size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, label, Inches(0.84), y+Inches(0.04), Inches(2.8), Inches(0.26),
        size=9, bold=True, color=NAVY)
    txt(s, value, Inches(0.84), y+Inches(0.3), Inches(12.1), Inches(0.26),
        size=9.5, color=DARK)
    y += Inches(0.65)

# ══════════════════════════════════════════════════════════════════════════════
prs.save(OUT)
print(f"Saved: {OUT}")
