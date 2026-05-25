from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Brand colours ──────────────────────────────────────────────
TEAL   = RGBColor(0x00, 0xAB, 0xBE)   # #00ABBE
ORANGE = RGBColor(0xF9, 0x9E, 0x4B)   # #F99E4B
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x0F, 0x16, 0x29)
LGREY  = RGBColor(0xF4, 0xF6, 0xF9)
MGREY  = RGBColor(0x8A, 0x94, 0xA6)
TEAL20 = RGBColor(0xCC, 0xED, 0xF2)
ORG20  = RGBColor(0xFD, 0xE8, 0xCB)

W = Inches(13.33)
H = Inches(7.5)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H

BLANK = prs.slide_layouts[6]   # truly blank layout

# ── Helper utilities ───────────────────────────────────────────
def rgb(r,g,b): return RGBColor(r,g,b)

def add_rect(slide, x, y, w, h, fill, alpha=None):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    return shape

def add_text(slide, text, x, y, w, h,
             size=18, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_para(tf, text, size=14, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, space_before=0, italic=False):
    from pptx.util import Pt as _Pt
    from pptx.oxml.ns import qn
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = _Pt(space_before)
    run = p.add_run()
    run.text = text
    run.font.size = _Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p


def slide_header(slide, section_tag, title, subtitle=None):
    """Teal top bar with title area."""
    add_rect(slide, 0, 0, 13.33, 1.6, TEAL)
    add_rect(slide, 0, 1.6, 13.33, 5.9, LGREY)
    add_text(slide, section_tag, 0.35, 0.12, 5, 0.45,
             size=10, bold=True, color=ORG20, align=PP_ALIGN.LEFT)
    add_text(slide, title, 0.35, 0.45, 9, 0.75,
             size=30, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_text(slide, subtitle, 0.35, 1.15, 10, 0.42,
                 size=13, bold=False, color=TEAL20, align=PP_ALIGN.LEFT)

def card(slide, x, y, w, h, bg, title, body_lines,
         title_color=WHITE, body_color=WHITE,
         title_size=13, body_size=11, accent=None):
    add_rect(slide, x, y, w, h, bg)
    if accent:
        add_rect(slide, x, y, 0.06, h, accent)
    add_text(slide, title, x+0.18, y+0.13, w-0.25, 0.35,
             size=title_size, bold=True, color=title_color)
    yy = y + 0.48
    for line in body_lines:
        add_text(slide, line, x+0.18, yy, w-0.28, 0.28,
                 size=body_size, color=body_color, wrap=True)
        yy += 0.28
    return yy

def stat_box(slide, x, y, w, h, number, label, bg=TEAL, num_color=WHITE, lbl_color=WHITE):
    add_rect(slide, x, y, w, h, bg)
    add_text(slide, number, x, y+0.12, w, 0.55,
             size=32, bold=True, color=num_color, align=PP_ALIGN.CENTER)
    add_text(slide, label, x, y+0.65, w, 0.38,
             size=11, bold=False, color=lbl_color, align=PP_ALIGN.CENTER)

def bullet_box(slide, x, y, w, h, bg, items, bullet="▸",
               item_size=11, item_color=WHITE, title=None, title_size=13):
    add_rect(slide, x, y, w, h, bg)
    yy = y + 0.12
    if title:
        add_text(slide, title, x+0.15, yy, w-0.2, 0.32,
                 size=title_size, bold=True, color=item_color)
        yy += 0.36
    for itm in items:
        add_text(slide, f"{bullet}  {itm}", x+0.15, yy, w-0.2, 0.3,
                 size=item_size, color=item_color, wrap=True)
        yy += 0.29

def section_divider(slide, number, title, subtitle):
    add_rect(slide, 0, 0, 13.33, 7.5, DARK)
    add_rect(slide, 0, 0, 0.12, 7.5, TEAL)
    add_rect(slide, 0, 3.4, 13.33, 0.06, ORANGE)
    add_text(slide, number, 0.6, 0.5, 5, 1.5,
             size=110, bold=True, color=RGBColor(0x1A,0x24,0x3E), align=PP_ALIGN.LEFT)
    add_text(slide, title, 0.6, 2.4, 10, 0.85,
             size=38, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    add_text(slide, subtitle, 0.6, 3.25, 10.5, 0.55,
             size=15, bold=False, color=TEAL20, align=PP_ALIGN.LEFT, italic=True)


# ══════════════════════════════════════════════════════════════
# SLIDE 1 — COVER
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, 13.33, 7.5, DARK)
add_rect(s, 0, 0, 5.5, 7.5, TEAL)           # left teal panel
add_rect(s, 5.5, 0, 0.08, 7.5, ORANGE)      # divider stripe
add_rect(s, 5.5, 5.8, 7.83, 0.06, ORANGE)   # bottom accent line

# Left panel content
add_text(s, "GOLDEN PETROL", 0.4, 1.0, 4.8, 0.75,
         size=34, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_text(s, "INVESTMENT CO.", 0.4, 1.7, 4.8, 0.6,
         size=28, bold=False, color=ORG20, align=PP_ALIGN.LEFT)
add_rect(s, 0.4, 2.45, 3.5, 0.05, WHITE)
add_text(s, "DIGITAL MARKETING\nPROPOSAL", 0.4, 2.6, 4.8, 1.1,
         size=20, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_text(s, "Powered by Tracking — Your End-to-End\nMarketing Growth Partner in KSA", 0.4, 3.8, 4.7, 0.85,
         size=13, color=TEAL20, align=PP_ALIGN.LEFT, italic=True)

# Right panel — key stats
add_text(s, "WHY NOW?", 6.0, 0.55, 7.0, 0.45,
         size=11, bold=True, color=ORANGE, align=PP_ALIGN.LEFT)
add_text(s, "KSA Fuel & Mobility\nMarket at a Glance", 6.0, 1.0, 7.0, 0.95,
         size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

stats = [
    ("SAR 47B+", "Fuel market annual value"),
    ("10M+",     "Registered vehicles in KSA"),
    ("440+",     "Golden Petrol branches"),
    ("78%",      "Saudi mobile internet penetration"),
]
sy = 2.15
for num, lbl in stats:
    add_rect(s, 6.0, sy, 3.3, 0.95, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 6.0, sy, 0.07, 0.95, ORANGE)
    add_text(s, num, 6.2, sy+0.06, 2.8, 0.48,
             size=26, bold=True, color=ORANGE, align=PP_ALIGN.LEFT)
    add_text(s, lbl, 6.2, sy+0.52, 3.0, 0.35,
             size=11, color=TEAL20, align=PP_ALIGN.LEFT)
    sy += 1.08

add_text(s, "PREPARED BY  ·  TRACKING  ·  MAY 2026", 6.0, 6.9, 7.0, 0.4,
         size=9, color=MGREY, align=PP_ALIGN.LEFT)
add_text(s, "CONFIDENTIAL  ·  FOR GOLDEN PETROL INVESTMENT CO.", 0.4, 6.9, 5.0, 0.4,
         size=9, color=RGBColor(0x5A,0x6A,0x8A), align=PP_ALIGN.LEFT)


# ══════════════════════════════════════════════════════════════
# SLIDE 2 — TABLE OF CONTENTS
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, 13.33, 7.5, DARK)
add_rect(s, 0, 0, 0.12, 7.5, TEAL)
add_text(s, "TABLE OF CONTENTS", 0.5, 0.22, 12, 0.55,
         size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_rect(s, 0.5, 0.82, 12.5, 0.05, ORANGE)

toc = [
    ("01", "Overall Positioning",         "Tracking as Golden Petrol's marketing engine"),
    ("02", "Market Opportunity",           "KSA fuel, mobility & digital landscape"),
    ("03", "What Tracking Can Do",         "Unified marketing ecosystem under one roof"),
    ("04", "Digital Campaigns & Touchpoints", "Core campaigns, channels & integrations"),
    ("05", "Seasonal & Thematic Campaigns","National Day, Ramadan, Summer, Year-End"),
    ("06", "SMS & Direct Marketing",       "Geo-targeted, automated, personalised outreach"),
    ("07", "Partner Campaigns",            "Co-branded programs with automotive & lifestyle brands"),
    ("08", "Branch & Station Promotion",   "Hyper-local digital targeting for every location"),
    ("09", "App Growth Strategy",          "Installs, engagement, referrals & retention"),
    ("10", "On-Ground Activations",        "LED screens, signage, pump toppers & in-station media"),
]

col1 = toc[:5]
col2 = toc[5:]

for i, (num, title, desc) in enumerate(col1):
    y = 1.05 + i * 1.18
    add_rect(s, 0.5, y, 5.8, 1.05, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 0.5, y, 0.07, 1.05, TEAL)
    add_text(s, num, 0.75, y+0.06, 0.65, 0.42,
             size=22, bold=True, color=TEAL, align=PP_ALIGN.LEFT)
    add_text(s, title, 1.45, y+0.06, 4.6, 0.38,
             size=14, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    add_text(s, desc, 1.45, y+0.48, 4.6, 0.42,
             size=10, color=MGREY, align=PP_ALIGN.LEFT)

for i, (num, title, desc) in enumerate(col2):
    y = 1.05 + i * 1.18
    add_rect(s, 6.95, y, 5.9, 1.05, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 6.95, y, 0.07, 1.05, ORANGE)
    add_text(s, num, 7.2, y+0.06, 0.65, 0.42,
             size=22, bold=True, color=ORANGE, align=PP_ALIGN.LEFT)
    add_text(s, title, 7.9, y+0.06, 4.6, 0.38,
             size=14, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    add_text(s, desc, 7.9, y+0.48, 4.6, 0.42,
             size=10, color=MGREY, align=PP_ALIGN.LEFT)


# ══════════════════════════════════════════════════════════════
# SLIDE 3 — OVERALL POSITIONING
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "01  ·  OVERALL POSITIONING",
             "Tracking: The Marketing Arm of Golden Petrol",
             "We don't just run ads — we build your entire marketing ecosystem.")

# 3 positioning pillars
pillars = [
    (TEAL,   "🏆  Marketing Authority",
     ["Tracking operates as Golden Petrol's", "dedicated marketing division —", "strategy, execution & analytics."]),
    (ORANGE, "📡  Full-Spectrum Reach",
     ["Paid media, SEO, SMS, partnerships,", "on-ground — every touchpoint", "owned and optimised by one team."]),
    (DARK,   "📈  Scalable Growth Engine",
     ["From station launches to loyalty", "programs — we scale customer", "acquisition across the Kingdom."]),
]
px = 0.4
for bg, title, lines in pillars:
    add_rect(s, px, 1.75, 4.1, 4.8, bg)
    add_rect(s, px, 1.75, 4.1, 0.08, ORANGE if bg==DARK else WHITE)
    add_text(s, title, px+0.2, 1.95, 3.7, 0.52,
             size=15, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    yy = 2.6
    for ln in lines:
        add_text(s, ln, px+0.2, yy, 3.65, 0.35,
                 size=12, color=TEAL20 if bg==DARK else RGBColor(0xE8,0xF8,0xFA),
                 align=PP_ALIGN.LEFT)
        yy += 0.35
    px += 4.35

# Bottom banner
add_rect(s, 0.4, 6.72, 12.53, 0.52, RGBColor(0x1A,0x24,0x3E))
add_text(s,
    "Tracking amplifies Golden Petrol's market presence, drives customer acquisition, and builds long-term brand equity across KSA.",
    0.6, 6.76, 12.1, 0.42, size=12, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════
# SLIDE 4 — MARKET OPPORTUNITY (Narrative)
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "02  ·  MARKET OPPORTUNITY",
             "Why KSA Fuel & Mobility is a Digital Gold Mine",
             "The market is huge — and the window to capture digital-first customers is open right now.")

# Left column — market narrative cards
cards_l = [
    (TEAL,   "Fuel & Mobility Market",
     "SAR 47B+ annual market. 10M+ registered vehicles. 440+ Golden Petrol branches ready to serve."),
    (RGBColor(0x0D,0x8E,0xA0), "Digital Behaviour Shift",
     "78% of Saudis shop and discover services on mobile. Google Maps drives footfall. Apps drive loyalty."),
    (RGBColor(0x0A,0x72,0x82), "Car Ownership Growth",
     "Saudi Arabia records 12–15% annual growth in car registrations, fuelling demand for regular service."),
]
y = 1.75
for bg, title, body in cards_l:
    add_rect(s, 0.4, y, 6.0, 1.38, bg)
    add_rect(s, 0.4, y, 0.07, 1.38, ORANGE)
    add_text(s, title, 0.62, y+0.1, 5.5, 0.38, size=13, bold=True, color=WHITE)
    add_text(s, body,  0.62, y+0.5, 5.5, 0.78, size=11, color=TEAL20, wrap=True)
    y += 1.5

# Right column — opportunity cards
cards_r = [
    (ORANGE, "Loyalty & App Engagement",
     "Customers who use a branded fuel app visit 2.4× more frequently. Loyalty = lifetime value."),
    (RGBColor(0xE0,0x82,0x28), "Digital Transactions",
     "In-app payments, wallet top-ups, and QR-based fuelling are the next convenience frontier in KSA."),
    (RGBColor(0xC0,0x6A,0x18), "Reward-Driven Behaviour",
     "Saudi consumers respond strongly to points, cashback, and branded reward ecosystems."),
]
y = 1.75
for bg, title, body in cards_r:
    add_rect(s, 6.9, y, 6.0, 1.38, bg)
    add_rect(s, 6.9, y, 0.07, 1.38, TEAL)
    add_text(s, title, 7.12, y+0.1, 5.5, 0.38, size=13, bold=True, color=WHITE)
    add_text(s, body,  7.12, y+0.5, 5.5, 0.78, size=11, color=DARK, wrap=True)
    y += 1.5


# ══════════════════════════════════════════════════════════════
# SLIDE 5 — MARKET STATS INFOGRAPHIC
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, 13.33, 7.5, DARK)
add_rect(s, 0, 0, 13.33, 1.1, TEAL)
add_text(s, "KSA Market Snapshot — By the Numbers", 0.5, 0.22, 12, 0.65,
         size=28, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "02  ·  MARKET OPPORTUNITY", 0.5, 0.82, 12, 0.25,
         size=9, bold=True, color=ORG20, align=PP_ALIGN.CENTER)

big_stats = [
    ("SAR 47B+", "Annual fuel market value"),
    ("10M+",     "Registered vehicles"),
    ("78%",      "Mobile internet users"),
    ("440+",     "Golden Petrol branches"),
    ("2.4×",     "App user visit frequency"),
    ("65%",      "Saudis under 35 yrs old"),
]
cols = 3
xs = [0.4, 4.65, 8.9]
ys = [1.25, 4.0]
for i, (num, lbl) in enumerate(big_stats):
    row, col = divmod(i, cols)
    bx, by = xs[col], ys[row]
    bg = TEAL if i % 2 == 0 else RGBColor(0x1A,0x24,0x3E)
    add_rect(s, bx, by, 4.0, 2.4, bg)
    if bg != TEAL:
        add_rect(s, bx, by, 4.0, 0.08, ORANGE)
    add_text(s, num, bx, by+0.35, 4.0, 1.1,
             size=46, bold=True, color=ORANGE if bg!=TEAL else WHITE,
             align=PP_ALIGN.CENTER)
    add_text(s, lbl, bx, by+1.55, 4.0, 0.6,
             size=13, color=TEAL20 if bg!=TEAL else DARK,
             align=PP_ALIGN.CENTER)

add_text(s, "Source: GASTAT, Google KSA Report 2024, Industry Analysis",
         0.5, 7.2, 12, 0.28, size=8, color=MGREY, align=PP_ALIGN.CENTER, italic=True)


# ══════════════════════════════════════════════════════════════
# SLIDE 6 — WHAT TRACKING CAN DO (Overview)
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "03  ·  WHAT TRACKING CAN DO",
             "Marketing Under One Umbrella",
             "A centralised marketing ecosystem — branding, campaigns, loyalty, analytics — all in one place.")

# Central hub visual (text-based)
add_rect(s, 4.67, 2.8, 3.98, 1.55, TEAL)
add_text(s, "🏢  GOLDEN PETROL\nMARKETING HUB", 4.67, 2.85, 3.98, 1.45,
         size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

spokes = [
    (0.4,  1.7,  ORANGE, "Brand &\nCreative"),
    (3.3,  1.7,  TEAL,   "Paid Media\nCampaigns"),
    (9.1,  1.7,  TEAL,   "Customer\nCommunication"),
    (11.6, 1.7,  ORANGE, "Loyalty &\nRetention"),
    (0.4,  4.8,  TEAL,   "On-Ground\nActivations"),
    (3.3,  4.8,  ORANGE, "Analytics &\nReporting"),
    (9.1,  4.8,  ORANGE, "App Growth\nStrategy"),
    (11.6, 4.8,  TEAL,   "Partner &\nCo-Campaigns"),
]
for x, y, bg, label in spokes:
    add_rect(s, x, y, 2.55, 1.3, bg)
    add_text(s, label, x, y+0.22, 2.55, 0.85,
             size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s, 0.4, 6.72, 12.53, 0.52, RGBColor(0x1A,0x24,0x3E))
add_text(s, "Every element — from a social ad to an SMS to an LED screen at a pump — is orchestrated by Tracking.",
         0.6, 6.76, 12.1, 0.42, size=12, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════
# SLIDE 7 — DIGITAL STRATEGY ROADMAP
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "03  ·  WHAT TRACKING CAN DO",
             "Digital Strategy — The Growth Funnel",
             "A performance marketing funnel designed to move customers from awareness to loyal advocates.")

stages = [
    (TEAL,                    "AWARENESS",   "1", ["Snapchat & TikTok video ads", "Google Display & YouTube", "Social media brand presence", "Outdoor digital (LED screens)"]),
    (RGBColor(0x00,0x8A,0x9E),"INTEREST",    "2", ["Google Search campaigns", "Instagram & Facebook reels", "App Store visibility (ASO)", "Influencer & partner content"]),
    (ORANGE,                  "CONVERSION",  "3", ["App install campaigns", "Fuel discount first-use offers", "Station visit promotions", "QR codes at pump"]),
    (RGBColor(0xC8,0x70,0x15),"RETENTION",   "4", ["SMS loyalty reminders", "Push notification offers", "Gamified reward points", "Re-engagement campaigns"]),
]

sx = 0.4
for bg, stage, num, items in stages:
    add_rect(s, sx, 1.75, 3.1, 5.0, bg)
    add_text(s, num, sx+0.15, 1.88, 0.6, 0.55,
             size=30, bold=True, color=RGBColor(0xFF,0xFF,0xFF) if bg==TEAL or bg==ORANGE
             else WHITE, align=PP_ALIGN.LEFT)
    add_text(s, stage, sx+0.75, 1.95, 2.2, 0.42,
             size=14, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    add_rect(s, sx+0.15, 2.52, 2.65, 0.04, WHITE)
    yy = 2.65
    for itm in items:
        add_text(s, f"▸  {itm}", sx+0.15, yy, 2.75, 0.32,
                 size=11, color=RGBColor(0xE8,0xF8,0xFA), wrap=True)
        yy += 0.33
    # Arrow between stages
    if sx < 9.9:
        add_text(s, "▶", sx+3.12, 3.05, 0.22, 0.45,
                 size=20, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
    sx += 3.35


# ══════════════════════════════════════════════════════════════
# SLIDE 8 — DIGITAL CAMPAIGNS & TOUCHPOINTS (Core Campaigns)
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "04  ·  DIGITAL CAMPAIGNS & TOUCHPOINTS",
             "Core Campaign Types",
             "Three campaign tiers targeting motorists, fleet owners, and app users across every stage.")

campaigns = [
    (TEAL,   "📣  AWARENESS",
     "Target motorists & fleet owners",
     ["Snapchat Story Ads + Location Targeting",
      "TikTok In-Feed & Top View for Saudi youth",
      "YouTube Pre-Roll + Bumper Ads",
      "Facebook/Instagram Reels (Arabic-first)",
      "Google Display Network KSA-wide"]),
    (ORANGE, "🎯  CONVERSION",
     "Drive app installs & station visits",
     ["Google Search — oil change, car service KSA",
      "Meta App Install campaigns (iOS & Android)",
      "Snapchat Swipe-Up to booking page",
      "Google Performance Max + UAC",
      "TikTok App Install campaigns"]),
    (DARK,   "🔁  RETARGETING",
     "Boost repeat usage & loyalty",
     ["Facebook/Instagram 7-14-30 day retargeting",
      "Google Display remarketing to app visitors",
      "Snapchat Custom Audience re-engagement",
      "SMS automated loyalty sequences",
      "Push notifications for lapsed users"]),
]
px = 0.4
for bg, title, sub, items in campaigns:
    add_rect(s, px, 1.75, 4.1, 5.0, bg)
    add_rect(s, px, 1.75, 4.1, 0.06, ORANGE if bg==DARK else WHITE)
    add_text(s, title, px+0.18, 1.9, 3.75, 0.42, size=15, bold=True, color=WHITE)
    add_text(s, sub,   px+0.18, 2.35, 3.75, 0.35, size=11, color=TEAL20 if bg==DARK else ORG20, italic=True)
    add_rect(s, px+0.18, 2.75, 3.5, 0.04,
             ORANGE if bg==TEAL else (TEAL if bg==ORANGE else ORANGE))
    yy = 2.88
    for itm in items:
        add_text(s, f"▸  {itm}", px+0.18, yy, 3.75, 0.32, size=11,
                 color=RGBColor(0xE8,0xF8,0xFA) if bg!=ORANGE else DARK, wrap=True)
        yy += 0.34
    px += 4.35


# ══════════════════════════════════════════════════════════════
# SLIDE 9 — PLATFORM BREAKDOWN (Touchpoints Infographic)
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "04  ·  DIGITAL CAMPAIGNS & TOUCHPOINTS",
             "Platform Ecosystem & Integrations",
             "Every platform has a defined role. Every touchpoint is tracked and optimised.")

platforms = [
    ("Snapchat",    "#FFFC00", DARK,  "KSA's #1 Platform\nStory Ads · Geo-Targeting\nLocation-Based Campaigns"),
    ("TikTok",      "#69C9D0", DARK,  "Youth Awareness\nIn-Feed Video · Top View\nApp Install Campaigns"),
    ("Instagram",   "#E1306C", WHITE, "Reels & Stories\nConversion Campaigns\nArabic Creative-First"),
    ("X (Twitter)", "#1DA1F2", WHITE, "Announcement Ads\nBrand Conversations\nHashtag Campaigns"),
    ("Google",      "#34A853", WHITE, "Search + Maps\nPMax + UAC\nLocal Branch Visibility"),
    ("App Push",    "#00ABBE", WHITE, "In-App Banners\nPush Notifications\nPersonalised Offers"),
]

px = 0.4
for i, (plat, hex_col, txt_col, desc) in enumerate(platforms):
    r = int(hex_col[1:3],16); g = int(hex_col[3:5],16); b = int(hex_col[5:7],16)
    bg = RGBColor(r,g,b)
    add_rect(s, px, 1.75, 2.05, 3.9, bg)
    add_text(s, plat, px, 1.88, 2.05, 0.5, size=13, bold=True, color=txt_col, align=PP_ALIGN.CENTER)
    add_rect(s, px+0.15, 2.42, 1.75, 0.04, WHITE if txt_col==DARK else RGBColor(0xFF,0xFF,0xFF))
    yy = 2.55
    for ln in desc.split("\n"):
        add_text(s, ln, px+0.08, yy, 1.9, 0.32, size=10,
                 color=txt_col, align=PP_ALIGN.CENTER)
        yy += 0.32
    px += 2.18

# Integrations row
add_rect(s, 0.4, 5.82, 12.53, 0.05, ORANGE)
add_text(s, "INTEGRATIONS", 0.4, 5.95, 2.5, 0.38,
         size=11, bold=True, color=ORANGE)
integrations = ["Fleet Management Systems", "Payment Wallets & Reward Platforms",
                "Partner Apps & Automotive Brands", "Google Maps & Apple Maps"]
ix = 3.1
for intg in integrations:
    add_rect(s, ix, 5.95, 2.45, 0.72, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, ix, 5.95, 0.06, 0.72, TEAL)
    add_text(s, intg, ix+0.15, 6.06, 2.22, 0.5, size=10, color=WHITE, wrap=True)
    ix += 2.6


# ══════════════════════════════════════════════════════════════
# SLIDE 10 — SEASONAL & THEMATIC CAMPAIGNS
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "05  ·  SEASONAL & THEMATIC CAMPAIGNS",
             "Always-On Seasonal Calendar",
             "Year-round touchpoints that align Golden Petrol with moments that matter to Saudi customers.")

seasons = [
    (TEAL,   "🟢  Saudi National Day\nSept 23",
     ["National pride themed creatives", "Exclusive National Day fuel discounts",
      "Snapchat & Instagram story campaign", "Loyalty double-points week"]),
    (ORANGE, "🌙  Ramadan & Eid\nMar – Apr",
     ["Iftar travel fuel campaigns", "Eid road trip safety promotions",
      "Generous loyalty point multipliers", "Family-focused app engagement"]),
    (RGBColor(0x0A,0x72,0x82), "☀️  Summer Travel\nJun – Aug",
     ["Long-route fuel safety messaging", "Summer road trip discount bundles",
      "Fleet summer service promotions", "AC service + fuel combo campaigns"]),
    (RGBColor(0xC0,0x6A,0x18), "🎯  Year-End Push\nNov – Dec",
     ["Loyalty redemption drive", "Fleet contract renewal campaigns",
      "End-of-year app engagement bonus", "New year app install push"]),
]
px = 0.4
for bg, title, items in seasons:
    add_rect(s, px, 1.75, 3.08, 5.0, bg)
    add_rect(s, px, 1.75, 3.08, 0.06, WHITE)
    add_text(s, title, px+0.18, 1.9, 2.72, 0.75, size=13, bold=True, color=WHITE)
    add_rect(s, px+0.18, 2.72, 2.55, 0.04, WHITE)
    yy = 2.85
    for itm in items:
        add_text(s, f"▸  {itm}", px+0.18, yy, 2.75, 0.38, size=11,
                 color=RGBColor(0xE8,0xF8,0xFA) if bg in [TEAL, RGBColor(0x0A,0x72,0x82)]
                 else DARK, wrap=True)
        yy += 0.38
    px += 3.25


# ══════════════════════════════════════════════════════════════
# SLIDE 11 — SMS & DIRECT MARKETING
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "06  ·  SMS & DIRECT MARKETING",
             "Precision Outreach — Right Person, Right Time, Right Message",
             "Automated, geo-targeted and personalised SMS drives repeat visits and loyalty engagement.")

# Left: SMS types
add_rect(s, 0.4, 1.75, 5.8, 5.4, DARK)
add_rect(s, 0.4, 1.75, 0.08, 5.4, TEAL)
add_text(s, "SMS Campaign Types", 0.65, 1.88, 5.3, 0.45, size=15, bold=True, color=TEAL)

sms_types = [
    ("📢  Promotional Blasts",
     "Station openings, new service launches, limited-time fuel discounts"),
    ("🔁  Automated Loyalty Flows",
     "Triggered reminders: 'Your next oil change is due', reward point updates"),
    ("📍  Geo-Targeted SMS",
     "Sent to customers within 5km of a station — drive real-time footfall"),
    ("🎁  Discount & Voucher Codes",
     "Personalised offers based on visit history and loyalty tier"),
    ("📱  App Re-Engagement",
     "Win-back SMS for lapsed app users with incentive to return"),
]
yy = 2.42
for title, desc in sms_types:
    add_rect(s, 0.55, yy, 5.45, 0.88, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 0.55, yy, 0.06, 0.88, ORANGE)
    add_text(s, title, 0.75, yy+0.05, 5.1, 0.35, size=12, bold=True, color=ORANGE)
    add_text(s, desc,  0.75, yy+0.42, 5.1, 0.38, size=10, color=TEAL20, wrap=True)
    yy += 0.98

# Right: Mock SMS example UI
add_rect(s, 6.65, 1.75, 6.25, 5.4, LGREY)
add_text(s, "EXAMPLE: Automated SMS Flow", 6.85, 1.88, 5.8, 0.38,
         size=12, bold=True, color=DARK)

sms_examples = [
    (TEAL,   "Day 0 — Station Visit Detected",
     "\"Thanks for visiting Golden Petrol! 🚗\nEarn 50 bonus points on your next visit. Book now via app.\""),
    (ORANGE, "Day 7 — Re-engagement",
     "\"Zeeshan, your reward points expire in 7 days!\nRedeem now at any Golden Petrol station. 📍\""),
    (DARK,   "Day 14 — Oil Change Reminder",
     "\"Your oil change is due soon. 🔧\nBook in 2 taps via Golden Petrol App. Get 20% off today!\""),
]
yy = 2.38
for bg, tag, msg in sms_examples:
    add_rect(s, 6.8, yy, 5.9, 1.5, bg)
    add_rect(s, 6.8, yy, 5.9, 0.06, ORANGE if bg==DARK else WHITE)
    add_text(s, tag, 7.0, yy+0.1, 5.5, 0.32, size=10, bold=True, color=WHITE if bg==DARK else DARK)
    add_text(s, msg, 7.0, yy+0.45, 5.5, 0.95, size=10, color=TEAL20 if bg==DARK else RGBColor(0xE8,0xF8,0xFA),
             wrap=True, italic=True)
    yy += 1.62


# ══════════════════════════════════════════════════════════════
# SLIDE 12 — PARTNER CAMPAIGNS
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "07  ·  PARTNER CAMPAIGNS",
             "Co-Branded Growth — Stronger Together",
             "Strategic partnerships amplify reach, share costs, and deliver real value to Golden Petrol customers.")

partner_types = [
    (TEAL,   "🚗  Automotive Partners",
     ["Car dealerships & showrooms", "Tyre companies (Bridgestone, Michelin)", "Insurance firms (Tawuniya, Malath)", "Auto accessories brands"]),
    (ORANGE, "🚚  Fleet & Logistics",
     ["Delivery fleets (SMSA, Aramex)", "Ride-hailing platforms", "Corporate vehicle rental", "Construction & industrial fleet"]),
    (DARK,   "🍽️  Lifestyle & Rewards",
     ["Mall & retail loyalty synergy", "Restaurant & café partnerships", "Hotel & hospitality bundles", "Entertainment & leisure brands"]),
]
px = 0.4
for bg, title, items in partner_types:
    add_rect(s, px, 1.75, 4.1, 4.3, bg)
    add_rect(s, px, 1.75, 0.07, 4.3, ORANGE if bg==DARK else WHITE)
    add_text(s, title, px+0.18, 1.9, 3.75, 0.5, size=14, bold=True, color=WHITE)
    yy = 2.5
    for itm in items:
        add_text(s, f"▸  {itm}", px+0.18, yy, 3.75, 0.38, size=12,
                 color=TEAL20 if bg in [TEAL, DARK] else DARK, wrap=True)
        yy += 0.4
    px += 4.35

# How it works banner
add_rect(s, 0.4, 6.2, 12.53, 1.05, RGBColor(0x1A,0x24,0x3E))
add_rect(s, 0.4, 6.2, 12.53, 0.06, TEAL)
add_text(s, "HOW PARTNER CAMPAIGNS WORK", 0.6, 6.28, 12.0, 0.32,
         size=11, bold=True, color=TEAL)

steps = ["① Co-fund media buys", "② Joint branded creatives",
         "③ Shared loyalty rewards", "④ Combined SMS/push reach", "⑤ Cross-app promotions"]
ix = 0.6
for step in steps:
    add_text(s, step, ix, 6.65, 2.3, 0.42, size=11, color=ORANGE)
    ix += 2.42


# ══════════════════════════════════════════════════════════════
# SLIDE 13 — BRANCH & STATION PROMOTION
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "08  ·  BRANCH & STATION PROMOTION",
             "Hyper-Local Marketing — Every Branch, Every City",
             "Dedicated digital campaigns ensure each of the 440+ Golden Petrol stations drives maximum footfall.")

# Left: Tactics
add_rect(s, 0.4, 1.75, 5.8, 5.4, DARK)
add_rect(s, 0.4, 1.75, 0.08, 5.4, ORANGE)
add_text(s, "Promotion Tactics Per Branch", 0.65, 1.88, 5.3, 0.4, size=14, bold=True, color=ORANGE)

tactics = [
    ("📍  Google Maps Optimisation",
     "GMB profile, photos, reviews generation — rank #1 for 'petrol station near me'"),
    ("📱  Local Area Digital Targeting",
     "1–5km radius targeting on Snapchat, Meta, and Google for each branch"),
    ("⭐  Review Generation Campaigns",
     "Automated post-visit SMS requesting Google & App Store ratings"),
    ("🎪  On-Ground Activations",
     "In-station promotional displays, QR codes, and offer boards"),
    ("🔍  Google Search by City",
     "City-specific search campaigns: 'petrol station Riyadh', 'oil change Jeddah'"),
]
yy = 2.38
for title, desc in tactics:
    add_rect(s, 0.55, yy, 5.45, 0.93, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 0.55, yy, 0.06, 0.93, TEAL)
    add_text(s, title, 0.75, yy+0.06, 5.1, 0.35, size=12, bold=True, color=TEAL)
    add_text(s, desc,  0.75, yy+0.44, 5.1, 0.4, size=10, color=TEAL20, wrap=True)
    yy += 1.02

# Right: Branch launch process infographic
add_rect(s, 6.65, 1.75, 6.25, 5.4, LGREY)
add_text(s, "Branch Launch Playbook", 6.85, 1.88, 5.8, 0.4,
         size=14, bold=True, color=DARK)

steps_launch = [
    (TEAL,   "1", "Pre-Launch\n(Week -2)",
     "Google Maps live, Local SEO set, Radius ads activated"),
    (ORANGE, "2", "Launch Week",
     "Opening offer SMS blast, Snapchat geo-story, Google Local ads"),
    (DARK,   "3", "Post-Launch\n(Month 1)",
     "Review collection, loyalty enrolment, retargeting warm visitors"),
    (RGBColor(0x0A,0x72,0x82), "4", "Ongoing",
     "Monthly local campaigns, seasonal promotions, rank monitoring"),
]
yy = 2.38
for bg, num, stage, desc in steps_launch:
    add_rect(s, 6.8, yy, 5.9, 1.17, bg)
    add_text(s, num, 6.95, yy+0.12, 0.55, 0.65, size=28, bold=True, color=WHITE)
    add_text(s, stage, 7.58, yy+0.1, 2.5, 0.5, size=13, bold=True, color=WHITE)
    add_text(s, desc, 7.58, yy+0.62, 4.8, 0.5, size=10, color=TEAL20 if bg!=ORANGE else DARK, wrap=True)
    yy += 1.28


# ══════════════════════════════════════════════════════════════
# SLIDE 14 — APP GROWTH STRATEGY
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "09  ·  APP GROWTH STRATEGY",
             "From Zero to 1M Users — The App Growth Engine",
             "A multi-channel, incentive-first strategy to acquire, engage, and retain Golden Petrol app users.")

# App growth mechanics (top row)
add_text(s, "HOW WE BRING PEOPLE TO THE APP", 0.4, 1.78, 12.5, 0.38,
         size=12, bold=True, color=TEAL)
add_rect(s, 0.4, 2.18, 12.53, 0.04, TEAL)

mechanics = [
    (TEAL,   "🎁  Fuel Discounts",   "First fill discount\nfor app installs"),
    (ORANGE, "🎮  Gamified Loyalty",  "Points, badges &\nreward milestones"),
    (DARK,   "📲  In-Station QR",     "Scan at pump to\ndownload + earn"),
    (TEAL,   "👥  Referral Program",  "Refer a friend —\nboth earn points"),
    (ORANGE, "🔔  Push Notifications","Personalised deals\ndrive return visits"),
]
px = 0.4
for bg, title, desc in mechanics:
    add_rect(s, px, 2.3, 2.4, 1.85, bg)
    add_text(s, title, px+0.12, 2.42, 2.18, 0.45, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s, desc, px+0.1, 2.9, 2.2, 0.6, size=11, color=RGBColor(0xE8,0xF8,0xFA),
             align=PP_ALIGN.CENTER, wrap=True)
    px += 2.55

# App promotion channels (bottom row)
add_text(s, "APP PROMOTION CHANNELS", 0.4, 4.38, 12.5, 0.38, size=12, bold=True, color=ORANGE)
add_rect(s, 0.4, 4.78, 12.53, 0.04, ORANGE)

channels = [
    (RGBColor(0x1A,0x24,0x3E), "Social Ads",        "Meta, TikTok, Snapchat\napp install campaigns"),
    (RGBColor(0x1A,0x24,0x3E), "Google UAC",         "Universal App Campaign\nacross Search & Play"),
    (RGBColor(0x1A,0x24,0x3E), "SMS Invite Links",   "Direct download link\nblasted to database"),
    (RGBColor(0x1A,0x24,0x3E), "Ride-Hailing Promo", "Uber/Careem in-app\nads to drivers"),
    (RGBColor(0x1A,0x24,0x3E), "Station QR Codes",   "Every pump, receipt &\nin-station screen"),
]
px = 0.4
for bg, title, desc in channels:
    add_rect(s, px, 4.9, 2.4, 1.88, bg)
    add_rect(s, px, 4.9, 2.4, 0.07, TEAL)
    add_text(s, title, px+0.12, 5.02, 2.18, 0.38, size=12, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    add_text(s, desc, px+0.1, 5.42, 2.2, 0.65, size=11, color=WHITE, align=PP_ALIGN.CENTER, wrap=True)
    px += 2.55


# ══════════════════════════════════════════════════════════════
# SLIDE 15 — ON-GROUND ACTIVATIONS
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "10  ·  ON-GROUND ACTIVATIONS",
             "Branded In-Station Media Ecosystem",
             "Every Golden Petrol station becomes a marketing touchpoint — digital and physical working together.")

activations = [
    (TEAL,   "📺  LED Screens",
     "Large-format LED screens at forecourt displaying:\nCurrent promotions & offers  •  Partner campaign ads  "
     "•  Loyalty program updates  •  Seasonal campaign visuals"),
    (ORANGE, "⛽  Pump Toppers",
     "Branded toppers on each pump nozzle point showing:\nApp download QR codes  •  Active fuel discounts  "
     "•  Loyalty point earn rates  •  Partner offers"),
    (DARK,   "🪟  Branded Signage",
     "Internal and external station signage featuring:\nGolden Petrol brand identity  •  Campaign messaging  "
     "•  Partner co-branding spaces  •  Wayfinding & service menus"),
    (RGBColor(0x0A,0x72,0x82), "📱  Digital Integration",
     "On-ground assets connect to digital ecosystem:\nQR codes → App installs  •  NFC taps → Loyalty points  "
     "•  Screens → Real-time campaign sync  •  On-site WiFi → Engagement prompts"),
]
py = 1.75
for i, (bg, title, body) in enumerate(activations):
    if i < 2:
        px = 0.4 if i == 0 else 6.92
        py_use = 1.75
    else:
        px = 0.4 if i == 2 else 6.92
        py_use = 4.55
    add_rect(s, px, py_use, 6.1, 2.55, bg)
    add_rect(s, px, py_use, 6.1, 0.07, ORANGE if bg==DARK else WHITE)
    add_text(s, title, px+0.2, py_use+0.15, 5.7, 0.45, size=14, bold=True, color=WHITE)
    add_rect(s, px+0.2, py_use+0.65, 5.3, 0.04, WHITE)
    add_text(s, body, px+0.2, py_use+0.78, 5.65, 1.6, size=11,
             color=TEAL20 if bg in [TEAL, DARK, RGBColor(0x0A,0x72,0x82)] else DARK,
             wrap=True)


# ══════════════════════════════════════════════════════════════
# SLIDE 16 — CAMPAIGN EXAMPLES (Designed Mock-Ups)
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "CAMPAIGN EXAMPLES",
             "What Your Campaigns Will Look Like",
             "Illustrative ad examples across key platforms — Arabic-first, brand-consistent, conversion-focused.")

# Snapchat story mock
add_rect(s, 0.4, 1.75, 2.8, 5.1, DARK)
add_rect(s, 0.4, 1.75, 2.8, 0.5, RGBColor(0xFF,0xFC,0x00))
add_text(s, "Snapchat", 0.4, 1.82, 2.8, 0.35, size=11, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_rect(s, 0.55, 2.42, 2.5, 3.2, RGBColor(0x1A,0x24,0x3E))
add_text(s, "🚗\nاحصل على خصم 20%\nعلى أول زيارة", 0.55, 2.55, 2.5, 1.4,
         size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "Golden Petrol", 0.55, 3.85, 2.5, 0.4,
         size=11, color=ORANGE, align=PP_ALIGN.CENTER, bold=True)
add_text(s, "حمّل التطبيق الآن ▶", 0.55, 4.35, 2.5, 0.4,
         size=11, color=TEAL, align=PP_ALIGN.CENTER, bold=True)
add_rect(s, 0.78, 5.72, 2.05, 0.62, ORANGE)
add_text(s, "SWIPE UP ↑", 0.78, 5.78, 2.05, 0.45,
         size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "STORY AD", 0.4, 6.92, 2.8, 0.32, size=9, color=MGREY, align=PP_ALIGN.CENTER, bold=True)

# Google Search mock
add_rect(s, 3.65, 1.75, 5.6, 5.1, LGREY)
add_text(s, "Google Search", 3.65, 1.82, 5.6, 0.42, size=12, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_rect(s, 3.8, 2.32, 5.3, 0.42, WHITE)
add_text(s, "🔍  oil change near me Riyadh", 3.85, 2.38, 5.2, 0.3, size=11, color=DARK)
add_rect(s, 3.8, 2.88, 5.3, 1.95, WHITE)
add_rect(s, 3.8, 2.88, 5.3, 0.07, RGBColor(0x34,0xA8,0x53))
add_text(s, "Ad", 3.85, 2.97, 0.4, 0.3, size=9, bold=True, color=RGBColor(0x34,0xA8,0x53))
add_text(s, "Golden Petrol | Oil Change from SAR 89", 4.28, 2.97, 4.6, 0.32,
         size=13, bold=True, color=RGBColor(0x19,0x00,0xFF))
add_text(s, "goldenpetrol.com/oil-change", 3.85, 3.32, 5.1, 0.3, size=10, color=RGBColor(0x34,0xA8,0x53))
add_text(s, "Get 20% off your first oil change. Book online\nor walk-in at 440+ locations across KSA.\n✓ Fast Service  ✓ Certified Technicians  ✓ Free Multi-Point Inspection",
         3.85, 3.65, 5.1, 0.85, size=10, color=DARK, wrap=True)
add_rect(s, 3.8, 4.95, 5.3, 1.58, WHITE)
add_text(s, "SMS Example", 3.85, 5.05, 5.1, 0.32, size=11, bold=True, color=DARK)
add_rect(s, 3.8, 5.45, 5.3, 0.05, TEAL)
add_text(s, "Golden Petrol: Your loyalty points expire soon! ⚡\n"
            "Redeem now at your nearest branch or via app.\n"
            "Reply STOP to unsubscribe.",
         3.85, 5.55, 5.1, 0.75, size=10, color=DARK, italic=True)
add_text(s, "SEARCH AD + SMS EXAMPLE", 3.65, 6.92, 5.6, 0.32,
         size=9, color=MGREY, align=PP_ALIGN.CENTER, bold=True)

# TikTok mock
add_rect(s, 9.7, 1.75, 3.2, 5.1, DARK)
add_rect(s, 9.7, 1.75, 3.2, 0.5, RGBColor(0x69,0xC9,0xD0))
add_text(s, "TikTok", 9.7, 1.82, 3.2, 0.35, size=11, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_rect(s, 9.85, 2.42, 2.9, 3.8, RGBColor(0x1A,0x24,0x3E))
add_text(s, "⛽ شاهد كيف يغيّر\nموظفونا الزيت في\n5 دقائق فقط! 🔧",
         9.85, 2.55, 2.9, 1.4, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "@GoldenPetrolKSA", 9.85, 4.2, 2.9, 0.38, size=10, color=ORANGE, align=PP_ALIGN.CENTER)
add_text(s, "حمّل التطبيق الآن 👇", 9.85, 4.65, 2.9, 0.38, size=10, color=TEAL, align=PP_ALIGN.CENTER)
add_rect(s, 9.85, 5.22, 2.9, 0.55, RGBColor(0x69,0xC9,0xD0))
add_text(s, "INSTALL NOW", 9.85, 5.28, 2.9, 0.38, size=12, bold=True, color=DARK, align=PP_ALIGN.CENTER)
add_text(s, "TIKTOK IN-FEED AD", 9.7, 6.92, 3.2, 0.32, size=9, color=MGREY, align=PP_ALIGN.CENTER, bold=True)


# ══════════════════════════════════════════════════════════════
# SLIDE 17 — REPORTING & KPIs
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "REPORTING & ANALYTICS",
             "What Gets Measured, Gets Optimised",
             "Full-funnel KPI framework with weekly, monthly, and quarterly reporting cadence.")

kpi_groups = [
    (TEAL,   "📲  APP GROWTH",
     ["Cost per App Install (CPI)", "App Store Conversion Rate",
      "Daily / Monthly Active Users", "In-App Booking Rate"]),
    (ORANGE, "📣  CAMPAIGNS",
     ["Click-Through Rate (CTR)", "Cost per Booking (CPB)",
      "Return on Ad Spend (ROAS)", "Cost per Lead — Fleet/Franchise"]),
    (DARK,   "🔁  RETENTION",
     ["Repeat Visit Rate", "Loyalty Program Enrolment",
      "SMS Open & Conversion Rate", "Push Notification CTR"]),
    (RGBColor(0x0A,0x72,0x82), "💰  REVENUE",
     ["Customer Acquisition Cost", "Customer Lifetime Value (LTV)",
      "Revenue per Channel", "Fleet Contract Value Closed"]),
]
px = 0.4
for bg, title, kpis in kpi_groups:
    add_rect(s, px, 1.75, 2.95, 4.2, bg)
    add_rect(s, px, 1.75, 2.95, 0.07, ORANGE if bg==DARK else WHITE)
    add_text(s, title, px+0.15, 1.88, 2.65, 0.42, size=12, bold=True, color=WHITE)
    yy = 2.42
    for kpi in kpis:
        add_rect(s, px+0.15, yy, 2.65, 0.6, RGBColor(0x1A,0x24,0x3E) if bg!=DARK
                 else RGBColor(0x0D,0x50,0x65))
        add_text(s, kpi, px+0.25, yy+0.12, 2.4, 0.38, size=11, color=WHITE, wrap=True)
        yy += 0.72
    px += 3.17

# Reporting cadence bar
add_rect(s, 0.4, 6.15, 12.53, 1.1, RGBColor(0x1A,0x24,0x3E))
add_rect(s, 0.4, 6.15, 12.53, 0.06, ORANGE)
add_text(s, "REPORTING CADENCE", 0.6, 6.22, 3.0, 0.38, size=11, bold=True, color=ORANGE)
cadence = [("Weekly", "Spend, CPI, ROAS, bookings snapshot"),
           ("Monthly", "Full funnel review + budget reallocation"),
           ("Quarterly", "Attribution deep-dive + LTV + roadmap")]
cx = 4.2
for period, desc in cadence:
    add_rect(s, cx, 6.22, 2.75, 0.92, TEAL)
    add_text(s, period, cx+0.1, 6.28, 2.55, 0.38, size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s, desc, cx+0.1, 6.65, 2.55, 0.42, size=9, color=DARK, align=PP_ALIGN.CENTER, wrap=True)
    cx += 3.0


# ══════════════════════════════════════════════════════════════
# SLIDE 18 — WHY NOW / MARKET TIMING
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, 13.33, 7.5, DARK)
add_rect(s, 0, 0, 0.12, 7.5, ORANGE)

add_text(s, "THE WINDOW IS OPEN.", 0.5, 0.5, 12.5, 1.1,
         size=52, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_rect(s, 0.5, 1.6, 8.0, 0.07, ORANGE)
add_text(s, "KSA's digital-first customers are choosing their fuel brand NOW.\nThose who invest in digital presence today will own the market for the next decade.",
         0.5, 1.78, 12.5, 0.85, size=16, color=TEAL20, italic=True)

reasons = [
    ("01", "Post-COVID digital acceleration: Saudis now expect app-based services across all industries."),
    ("02", "Vision 2030 is driving massive infrastructure investment — 440 branches is a head start."),
    ("03", "Competitors are still offline-first. Digital now = category leadership."),
    ("04", "App loyalty programs are proven to increase visit frequency by 2.4×."),
    ("05", "Tracking has the team, tools, and track record to make this happen — fast."),
]
yy = 2.85
for num, reason in reasons:
    add_rect(s, 0.5, yy, 12.4, 0.75, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 0.5, yy, 0.07, 0.75, ORANGE)
    add_text(s, num, 0.72, yy+0.1, 0.65, 0.52, size=20, bold=True, color=ORANGE)
    add_text(s, reason, 1.52, yy+0.14, 11.2, 0.48, size=13, color=WHITE, wrap=True)
    yy += 0.88

add_rect(s, 0.5, 7.08, 12.4, 0.3, TEAL)
add_text(s, "Every month without a digital strategy is market share left on the table.",
         0.5, 7.1, 12.4, 0.25, size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER, italic=True)


# ══════════════════════════════════════════════════════════════
# SLIDE 19 — WHY TRACKING
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
slide_header(s, "WHY TRACKING",
             "Why Tracking Is the Right Partner for Golden Petrol",
             "We bring the expertise, technology, and market knowledge to make Golden Petrol KSA's #1 fuel brand digitally.")

reasons_tracking = [
    (TEAL,   "🇸🇦  KSA Market Expertise",
     "Active campaigns running across Saudi Arabia. Arabic consumer behaviour, Snapchat dominance, WhatsApp habits — we know this market inside out."),
    (ORANGE, "📊  Performance-First Culture",
     "No vanity metrics. Every SAR spent is tracked to a conversion. We optimise for ROAS, CAC, and LTV — not impressions."),
    (DARK,   "🏗️  Full-Stack Capabilities",
     "Paid media, SEO, creative, CRM, SMS, on-ground — one accountable team. No agency handoffs, no gaps in execution."),
    (RGBColor(0x0A,0x72,0x82), "🤝  Partnership Mentality",
     "We treat Golden Petrol like our own brand. Senior team ownership, not junior account management. Invested in your growth."),
    (RGBColor(0xC0,0x6A,0x18), "⚡  Speed to Market",
     "Campaigns live within days, not weeks. Agile creative production. Real-time optimisation. We move at the speed of the market."),
    (RGBColor(0x1A,0x24,0x3E), "🌍  Multi-Market Experience",
     "Operating across KSA, UAE, UK, USA, Singapore & Australia. We bring global best practices to KSA execution."),
]

px = 0.4
py = 1.75
for i, (bg, title, body) in enumerate(reasons_tracking):
    if i > 0 and i % 3 == 0:
        py += 2.35
        px = 0.4
    add_rect(s, px, py, 4.3, 2.12, bg)
    add_rect(s, px, py, 0.07, 2.12, ORANGE if bg not in [ORANGE, RGBColor(0xC0,0x6A,0x18)] else WHITE)
    add_text(s, title, px+0.2, py+0.1, 3.95, 0.42, size=13, bold=True, color=WHITE)
    add_text(s, body, px+0.2, py+0.58, 3.95, 1.38, size=11,
             color=TEAL20 if bg in [TEAL, DARK, RGBColor(0x0A,0x72,0x82), RGBColor(0x1A,0x24,0x3E)]
             else DARK, wrap=True)
    px += 4.5


# ══════════════════════════════════════════════════════════════
# SLIDE 20 — CLOSING / CTA
# ══════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, 13.33, 7.5, DARK)
add_rect(s, 0, 0, 6.5, 7.5, TEAL)
add_rect(s, 6.5, 0, 0.1, 7.5, ORANGE)

# Left panel
add_text(s, "LET'S BUILD\nGOLDEN PETROL\nINTO KSA's #1\nFUEL BRAND.", 0.4, 0.8, 5.8, 3.5,
         size=34, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_rect(s, 0.4, 4.35, 5.0, 0.06, WHITE)
add_text(s, "Tracking will make Golden Petrol\nthe most visible, most trusted, and\nmost downloaded fuel brand in the Kingdom.",
         0.4, 4.52, 5.8, 1.1, size=14, color=RGBColor(0xCC,0xED,0xF2), italic=True)
add_text(s, "PREPARED BY  ·  TRACKING  ·  MAY 2026",
         0.4, 6.85, 5.8, 0.4, size=9, color=RGBColor(0x5A,0x9A,0xAA))

# Right panel — contact + next steps
add_text(s, "READY TO LAUNCH?", 6.85, 0.55, 6.1, 0.5,
         size=13, bold=True, color=ORANGE, align=PP_ALIGN.LEFT)
add_text(s, "Next Steps", 6.85, 1.1, 6.1, 0.55,
         size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_rect(s, 6.85, 1.7, 6.1, 0.05, ORANGE)

next_steps = [
    ("01", "Proposal review meeting with Golden Petrol team"),
    ("02", "Agree on campaign priorities and launch channels"),
    ("03", "Finalise budget allocation across platforms"),
    ("04", "Kick-off onboarding — accounts, pixels, tracking setup"),
    ("05", "First campaigns live within 7 business days"),
]
yy = 1.85
for num, step in next_steps:
    add_rect(s, 6.85, yy, 6.1, 0.68, RGBColor(0x1A,0x24,0x3E))
    add_rect(s, 6.85, yy, 0.07, 0.68, TEAL)
    add_text(s, num, 7.07, yy+0.08, 0.55, 0.48, size=16, bold=True, color=TEAL)
    add_text(s, step, 7.72, yy+0.13, 5.1, 0.42, size=12, color=WHITE, wrap=True)
    yy += 0.8

add_rect(s, 6.85, 6.55, 6.1, 0.68, ORANGE)
add_text(s, "CONFIDENTIAL  ·  FOR GOLDEN PETROL INVESTMENT CO.  ·  2026",
         6.85, 6.66, 6.1, 0.42, size=9, color=DARK, align=PP_ALIGN.CENTER, bold=True)

# ── Save ──────────────────────────────────────────────────────
output_path = "/projects/sandbox/GP/Golden_Petrol_Tracking_Proposal_2026.pptx"
prs.save(output_path)
print(f"✅ Saved: {output_path}")
print(f"   Slides: {len(prs.slides)}")
