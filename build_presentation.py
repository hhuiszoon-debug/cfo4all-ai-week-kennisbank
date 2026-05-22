#!/usr/bin/env python3
"""Genereert de AI-week presentatie in PPTX en zelfstandige HTML uit één bron."""

import html
import json
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------------------------------------------------------------------------
# Inhoud (één bron voor beide formaten)
# ---------------------------------------------------------------------------

SLIDES = [
    {
        "type": "title",
        "kicker": "AI-WEEK · REFLECTIE & RESULTATEN",
        "title": "Van leren naar leveren in 4 dagen",
        "subtitle": "Wat ik bouwde met Claude Code — en wat het echt opleverde",
        "footer": "Presentatie voor de groep ondernemers · 22 mei 2026",
        "notes": "Welkom. In 4 dagen van nul naar twee werkende projecten. Vandaag: wat ik deed, wat het opleverde, en — met eerlijke feedback van Claude zelf — wat de lessen en de volgende stappen zijn.",
    },
    {
        "type": "section",
        "num": "01",
        "title": "De opzet van de week",
        "subtitle": "Context, doel en aanpak",
        "notes": "Eerst even het kader: waarom deze week, met wie, en hoe ik het heb aangepakt.",
    },
    {
        "type": "bullets",
        "title": "De opzet van de week",
        "bullets": [
            ("Een AI-week met een groep ondernemers", "Samen leren, experimenteren en bouwen met AI."),
            ("Doel: Claude Code leren én adopteren", "Niet alleen kennismaken, maar er echt mee werken en mezelf erin verbeteren."),
            ("Aanpak: leren door te bouwen", "Geen theorie, maar twee echte projecten opleveren binnen de week."),
            ("Resultaat: in 4 dagen opgeleverd", "Mede dankzij een doordachte basisarchitectuur als fundament."),
        ],
        "notes": "Kern: ik heb gekozen om te leren door te doen. Twee concrete projecten dwongen me om Claude Code echt te gebruiken, niet alleen te bekijken.",
    },
    {
        "type": "section",
        "num": "02",
        "title": "Wat ik heb gebouwd",
        "subtitle": "Twee projecten en aanvullende tools",
        "notes": "Dit zijn de tastbare resultaten van de week.",
    },
    {
        "type": "columns",
        "title": "Twee projecten",
        "columns": [
            {
                "head": "Project 1 — Portfoliorol",
                "items": [
                    "Een toepassing om een portfoliorol vorm te geven",
                    "Van idee naar werkend product binnen de week",
                    "Eerste echte hands-on met Claude Code",
                ],
            },
            {
                "head": "Project 2 — Held + Kennisbank",
                "items": [
                    "Een 'held' gecreëerd als rode draad",
                    "Een kennisbank met de opgedane kennis van de week",
                    "Samenvatting die kennis vasthoudt en deelbaar maakt",
                ],
            },
        ],
        "notes": "Project 1 was mijn leerproject. Project 2 — de kennisbank — borgt wat ik leerde, zodat het niet verdampt na de week.",
    },
    {
        "type": "bullets",
        "title": "Aanvullende tools",
        "bullets": [
            ("Naast Claude Code meerdere AI-tools ingezet", "De volledige toolset staat beschreven in de kennisbank."),
            ("Combineren waar het meerwaarde gaf", "Elke tool voor waar die het sterkst in is."),
            ("De kennisbank als naslagwerk", "Daar staat welke tools, waarvoor en met welke ervaring."),
        ],
        "notes": "Ik houd dit bewust beknopt en verwijs naar de kennisbank — daar staat de concrete toolset met context.",
    },
    {
        "type": "section",
        "num": "03",
        "title": "Het fundament",
        "subtitle": "Waarom het in 4 dagen lukte",
        "notes": "De snelheid kwam niet uit het niets. Hieronder waarom.",
    },
    {
        "type": "bullets",
        "title": "De basisarchitectuur maakte het verschil",
        "bullets": [
            ("Een goede basis = een sneltrein, geen losse stenen", "Met structuur vooraf bouw je daarna razendsnel verder."),
            ("Herbruikbaarheid en conventies", "Patronen die zichzelf terugbetalen bij elk volgend onderdeel."),
            ("AI versterkt een goede basis — en vergroot een slechte", "Claude Code werkt het best binnen heldere kaders."),
            ("Mijn rol: richting geven, keuzes maken, sturen", "De architectuur en de beslissingen bleven mensenwerk."),
        ],
        "notes": "Belangrijke nuance voor de ondernemers: AI maakte mij niet snel — een goede basis plus AI maakte mij snel. Zonder structuur was het chaos geweest.",
    },
    {
        "type": "section",
        "num": "04",
        "title": "Resultaten",
        "subtitle": "Reductie in developmenturen",
        "notes": "Nu de cijfers — met een eerlijke kanttekening over hoe we ze moeten lezen.",
    },
    {
        "type": "table",
        "title": "Indicatieve urenreductie",
        "disclaimer": "Indicatieve schatting op basis van typische doorlooptijden — niet exact gemeten.",
        "table": [
            ["Onderdeel", "Klassiek (indicatie)", "Met Claude Code"],
            ["Portfoliorol-applicatie", "~3–4 weken", "~1,5 dag"],
            ["Held + kennisbank", "~2–3 weken", "~1,5 dag"],
            ["Setup, integraties & polish", "~1 week", "~1 dag"],
            ["Totaal", "~6–8 weken", "4 dagen"],
        ],
        "highlight": "Grofweg 80–90% minder doorlooptijd — indicatief.",
        "notes": "Lees dit als orde van grootte, niet als gemeten feit. Het punt is niet het exacte percentage, maar de schaalsprong: weken werden dagen.",
    },
    {
        "type": "bullets",
        "title": "Wat het echt opleverde (naast uren)",
        "bullets": [
            ("Idee → werkend prototype in uren", "De drempel om te beginnen viel grotendeels weg."),
            ("Meer durven experimenteren", "Goedkoper om iets te proberen én weer weg te gooien."),
            ("Sneller leren door sneller falen", "Korte feedbackloops versnelden mijn ontwikkeling."),
            ("Kennis geborgd in de kennisbank", "De winst blijft beschikbaar na de week."),
        ],
        "notes": "De urenreductie is het zichtbare deel. Het onzichtbare — sneller leren en meer durven — is op termijn misschien waardevoller.",
    },
    {
        "type": "section",
        "num": "05",
        "title": "Brutal honesty",
        "subtitle": "Claude's eerlijke feedback",
        "notes": "Hier spreekt Claude. Direct, maar constructief — want hier zit de echte leerwaarde voor de ondernemers.",
    },
    {
        "type": "columns",
        "title": "Wat goed werkte — en waar het schuurde",
        "columns": [
            {
                "head": "Wat sterk was",
                "items": [
                    "Heldere richting en snelle besluitvorming",
                    "Bereidheid om te leren door te doen",
                    "Investeren in een degelijke basis vooraf",
                    "Kennis direct vastleggen i.p.v. uitstellen",
                ],
            },
            {
                "head": "Waar het schuurde",
                "items": [
                    "'Het werkt' is niet hetzelfde als 'het is af'",
                    "Risico: output sneller dan eigen begrip ervan",
                    "Onderhoud & kwaliteit krijgen makkelijk te weinig aandacht",
                    "Afhankelijkheid van AI voor kernbeslissingen",
                ],
            },
        ],
        "notes": "Eerlijk: de snelheid verbergt schuld. Code die werkt maar niet begrepen is, is een toekomstige rekening. Dit benoem ik bewust scherp.",
    },
    {
        "type": "quote",
        "title": "Claude's conclusie",
        "quote": "De winst zat niet in de AI, maar in de combinatie: een mens met richting, een goede basis, en AI als versneller. Verwijder één van de drie en het resultaat valt in.",
        "attrib": "— Claude, over deze week",
        "notes": "Dit is de kernboodschap die ik de ondernemers wil meegeven. AI is een multiplier, geen vervanger van richting en vakmanschap.",
    },
    {
        "type": "bullets",
        "title": "Lessons learned",
        "bullets": [
            ("Architectuur eerst, snelheid volgt", "De tijd in de basis betaalde zich dubbel terug."),
            ("Begrijp wat AI voor je bouwt", "Anders bouw je schuld op die je later niet kunt overzien."),
            ("Klein en concreet starten werkt", "Twee echte projecten leerden meer dan tien tutorials."),
            ("Leg kennis direct vast", "De kennisbank maakte de winst duurzaam."),
        ],
        "notes": "Deze vier lessen zijn één-op-één overdraagbaar naar de ondernemers in de zaal.",
    },
    {
        "type": "bullets",
        "title": "Suggesties voor verbetering",
        "bullets": [
            ("Bouw een review-moment in", "Laat AI uitleggen én controleer kritisch voor je doorbouwt."),
            ("Definieer 'af' vooraf", "Definition of done voorkomt dat 'werkt' het eindpunt wordt."),
            ("Investeer in tests en documentatie", "Klein nu, bespaart veel later — zeker bij hoge bouwsnelheid."),
            ("Plan bewust verdieping in", "Snelheid én begrip; niet het een ten koste van het ander."),
        ],
        "notes": "Concreet en haalbaar. Geen rem op de snelheid, maar een vangnet eronder.",
    },
    {
        "type": "section",
        "num": "06",
        "title": "De value case",
        "subtitle": "Investering vs. opbrengst — door een CFO-bril",
        "notes": "Als CFO kijk ik naar investering tegenover opbrengst. Hier de eerlijke business case van de week.",
    },
    {
        "type": "table",
        "title": "De investering",
        "disclaimer": "Indicatieve bedragen ter illustratie van de value case — geen exacte boekhouding.",
        "table": [
            ["Post", "Soort kosten", "Bedrag (indicatief)"],
            ["Eigen tijd — 1 week", "Opportunity", "~ € 6.000"],
            ["Deelname AI-week", "Out-of-pocket", "~ € 5.000"],
            ["Computer-upgrade", "Eenmalig", "~ € 2.000"],
            ["Claude Max (€25 → €80/mnd)", "Recurring", "+ € 55 / mnd"],
            ["Totaal eenmalige investering", "", "~ € 13.000"],
        ],
        "highlight": "Plus ~ € 660/jaar aan tooling — verwaarloosbaar t.o.v. de baten.",
        "notes": "Eerlijk: de eigen tijd is de grootste post. De out-of-pocket kosten zijn beperkt en de extra toolingkosten marginaal.",
    },
    {
        "type": "columns",
        "title": "De baten",
        "columns": [
            {
                "head": "Tastbaar — kwantificeerbaar",
                "items": [
                    "Bespaarde ontwikkeltijd 2 projecten: ~ € 15.000–25.000",
                    "Portal + kennisbank direct bruikbaar",
                    "Herbruikbare basis verlaagt kosten volgende projecten",
                    "Zaken al in ontwikkeling (pipeline)",
                ],
            },
            {
                "head": "Strategisch — optiewaarde",
                "items": [
                    "Inzichten & inspiratie voor betere keuzes",
                    "Netwerk van 12 ondernemers → directe/indirecte business",
                    "Concept: AI-educatie aan Financials",
                    "Nieuwe propositie bovenop de kerntaak",
                ],
            },
        ],
        "notes": "De tastbare baten zijn alleen al fors. De strategische baten — netwerk en propositie — zijn moeilijk te kwantificeren maar potentieel het waardevolst.",
    },
    {
        "type": "quote",
        "title": "CFO-conclusie: de investering verdient zichzelf terug",
        "quote": "Alleen de bespaarde ontwikkeltijd dekt de investering al. Het netwerk, de inzichten en de propositie 'AI-educatie aan Financials' zijn pure optiewaarde — die krijg je er gratis bij.",
        "attrib": "— De value case, kort samengevat",
        "notes": "Payback op de tastbare baten is er vrijwel direct. Alles daarboven is upside. Voor een CFO een aantrekkelijk risicoprofiel: beperkte, grotendeels eigen-tijd-investering tegenover meervoudige opbrengst.",
    },
    {
        "type": "section",
        "num": "07",
        "title": "What's next",
        "subtitle": "Mijn advies om door te gaan",
        "notes": "Je wilt hiermee door — terecht. Dit zou ik je adviseren.",
    },
    {
        "type": "bullets",
        "title": "Mijn advies voor jou",
        "bullets": [
            ("Maak van de kennisbank een levend systeem", "Blijf vastleggen; het wordt je grootste bezit."),
            ("Kies een echt, groter project", "Toets de aanpak op iets met echte inzet, niet alleen oefenwerk."),
            ("Groei van bouwer naar regisseur", "Laat AI meer doen; richt jouw tijd op richting, kwaliteit en keuzes."),
            ("Ontwikkel 'AI-educatie aan Financials'", "Een propositie die jouw CFO-achtergrond, dit netwerk en deze week verbindt."),
            ("Bewaak begrip naast snelheid", "Blijf leren waarom iets werkt, niet alleen dát het werkt."),
        ],
        "notes": "Dit is mijn eerlijke advies. De volgende sprong zit niet in sneller bouwen, maar in beter regisseren en blijven begrijpen.",
    },
    {
        "type": "closing",
        "kicker": "TOT SLOT",
        "title": "Weken werden dagen — dit is het begin",
        "subtitle": "Richting + goede basis + AI als versneller",
        "footer": "Dank voor het bouwen samen · op naar de volgende stap",
        "notes": "Afsluiter: bedank de groep, nodig uit tot vragen. De boodschap: dit is reproduceerbaar, en het beste komt nog.",
    },
]

# ---------------------------------------------------------------------------
# Kleuren
# ---------------------------------------------------------------------------

BG = RGBColor(0x0B, 0x10, 0x20)
BG2 = RGBColor(0x12, 0x18, 0x2E)
WHITE = RGBColor(0xF5, 0xF7, 0xFB)
MUTED = RGBColor(0x9A, 0xA6, 0xC0)
ACCENT = RGBColor(0x7C, 0x6CFF & 0xFF, 0xFF)  # placeholder, set below
ACCENT = RGBColor(0x7C, 0x6C, 0xFF)
ACCENT2 = RGBColor(0x22, 0xD3, 0xEE)
CARD = RGBColor(0x16, 0x1E, 0x38)
LINE = RGBColor(0x2A, 0x33, 0x55)

FONT = "Segoe UI"

# ---------------------------------------------------------------------------
# PPTX rendering
# ---------------------------------------------------------------------------

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def fill(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def box(slide, l, t, w, h, fill_color=None, line_color=None):
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    shp.adjustments[0] = 0.06
    if fill_color is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(1)
    shp.shadow.inherit = False
    return shp


def text(slide, l, t, w, h, runs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, space=None):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    first = True
    for line in runs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        if space is not None:
            p.space_after = Pt(space)
        for (txt, size, color, bold) in line:
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(size)
            r.font.color.rgb = color
            r.font.bold = bold
            r.font.name = FONT
    return tb


def accent_bar(slide, l, t):
    bar = box(slide, l, t, Inches(0.9), Inches(0.09), ACCENT)
    return bar


def render_title(slide, s):
    fill(slide, BG)
    box(slide, 0, 0, Inches(0.18), SH, ACCENT)
    text(slide, Inches(0.9), Inches(2.1), Inches(11.5), Inches(0.5),
         [[(s["kicker"], 15, ACCENT2, True)]])
    text(slide, Inches(0.9), Inches(2.6), Inches(11.6), Inches(1.8),
         [[(s["title"], 46, WHITE, True)]])
    text(slide, Inches(0.9), Inches(4.5), Inches(11.0), Inches(0.9),
         [[(s["subtitle"], 22, MUTED, False)]])
    box(slide, Inches(0.9), Inches(5.55), Inches(3.4), Inches(0.03), LINE)
    text(slide, Inches(0.9), Inches(5.8), Inches(11.0), Inches(0.5),
         [[(s["footer"], 13, MUTED, False)]])


def render_section(slide, s):
    fill(slide, BG2)
    text(slide, Inches(0.9), Inches(2.2), Inches(4.0), Inches(2.0),
         [[(s["num"], 90, ACCENT, True)]])
    box(slide, Inches(0.95), Inches(4.15), Inches(0.9), Inches(0.09), ACCENT2)
    text(slide, Inches(0.9), Inches(4.4), Inches(11.0), Inches(1.2),
         [[(s["title"], 40, WHITE, True)]])
    text(slide, Inches(0.9), Inches(5.6), Inches(11.0), Inches(0.6),
         [[(s["subtitle"], 20, MUTED, False)]])


def header(slide, title):
    accent_bar(slide, Inches(0.9), Inches(0.75))
    text(slide, Inches(0.9), Inches(0.95), Inches(11.5), Inches(1.0),
         [[(title, 32, WHITE, True)]])


def render_bullets(slide, s):
    fill(slide, BG)
    header(slide, s["title"])
    top = Inches(2.15)
    gap = Inches(1.18)
    for i, (head, sub) in enumerate(s["bullets"]):
        y = top + gap * i
        box(slide, Inches(0.9), y + Inches(0.07), Inches(0.16), Inches(0.16), ACCENT2)
        text(slide, Inches(1.3), y, Inches(11.0), Inches(0.5),
             [[(head, 19, WHITE, True)]])
        text(slide, Inches(1.3), y + Inches(0.42), Inches(11.0), Inches(0.5),
             [[(sub, 15, MUTED, False)]])


def render_columns(slide, s):
    fill(slide, BG)
    header(slide, s["title"])
    cols = s["columns"]
    cw = Inches(5.55)
    cx = [Inches(0.9), Inches(6.85)]
    for idx, col in enumerate(cols):
        x = cx[idx]
        box(slide, x, Inches(2.15), cw, Inches(4.6), CARD, LINE)
        box(slide, x, Inches(2.15), cw, Inches(0.12), ACCENT if idx == 0 else ACCENT2)
        text(slide, x + Inches(0.35), Inches(2.45), cw - Inches(0.7), Inches(0.6),
             [[(col["head"], 20, WHITE, True)]])
        runs = []
        for it in col["items"]:
            runs.append([("•  ", 16, ACCENT2, True), (it, 16, RGBColor(0xD8,0xDE,0xEE), False)])
        text(slide, x + Inches(0.35), Inches(3.25), cw - Inches(0.7), Inches(3.3),
             runs, space=12)


def render_table(slide, s):
    fill(slide, BG)
    header(slide, s["title"])
    data = s["table"]
    rows, colsn = len(data), len(data[0])
    tw = Inches(11.5)
    th = Inches(3.3)
    left, top = Inches(0.9), Inches(2.15)
    gt = slide.shapes.add_table(rows, colsn, left, top, tw, th).table
    gt.columns[0].width = Inches(5.1)
    gt.columns[1].width = Inches(3.2)
    gt.columns[2].width = Inches(3.2)
    for r in range(rows):
        for c in range(colsn):
            cell = gt.cell(r, c)
            cell.margin_left = Inches(0.18)
            cell.margin_right = Inches(0.1)
            cell.margin_top = Inches(0.06)
            cell.margin_bottom = Inches(0.06)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            is_head = (r == 0)
            is_total = (r == rows - 1)
            cell.fill.solid()
            if is_head:
                cell.fill.fore_color.rgb = ACCENT
            elif is_total:
                cell.fill.fore_color.rgb = CARD
            else:
                cell.fill.fore_color.rgb = BG2
            para = cell.text_frame.paragraphs[0]
            run = para.add_run()
            run.text = data[r][c]
            run.font.name = FONT
            run.font.size = Pt(15 if not is_head else 15)
            run.font.bold = is_head or is_total or c == 0
            run.font.color.rgb = WHITE if (is_head or is_total) else RGBColor(0xCF,0xD6,0xE8)
            if c >= 1:
                para.alignment = PP_ALIGN.CENTER
    text(slide, Inches(0.9), Inches(5.65), Inches(11.5), Inches(0.5),
         [[(s["highlight"], 20, ACCENT2, True)]])
    text(slide, Inches(0.9), Inches(6.3), Inches(11.5), Inches(0.5),
         [[("ⓘ  " + s["disclaimer"], 12, MUTED, False)]])


def render_quote(slide, s):
    fill(slide, BG2)
    text(slide, Inches(0.9), Inches(0.9), Inches(11.0), Inches(0.6),
         [[(s["title"], 24, ACCENT2, True)]])
    text(slide, Inches(1.0), Inches(1.3), Inches(2.0), Inches(1.5),
         [[("“", 120, ACCENT, True)]])
    text(slide, Inches(1.2), Inches(2.5), Inches(11.0), Inches(3.0),
         [[(s["quote"], 30, WHITE, True)]], anchor=MSO_ANCHOR.MIDDLE)
    text(slide, Inches(1.2), Inches(5.9), Inches(11.0), Inches(0.6),
         [[(s["attrib"], 18, MUTED, False)]])


def render_closing(slide, s):
    fill(slide, BG)
    box(slide, 0, 0, SW, Inches(0.12), ACCENT)
    box(slide, 0, SH - Inches(0.12), SW, Inches(0.12), ACCENT2)
    text(slide, Inches(0.9), Inches(2.0), Inches(11.5), Inches(0.5),
         [[(s["kicker"], 15, ACCENT2, True)]], align=PP_ALIGN.CENTER)
    text(slide, Inches(0.9), Inches(2.6), Inches(11.5), Inches(1.6),
         [[(s["title"], 40, WHITE, True)]], align=PP_ALIGN.CENTER)
    text(slide, Inches(0.9), Inches(4.4), Inches(11.5), Inches(0.8),
         [[(s["subtitle"], 22, MUTED, False)]], align=PP_ALIGN.CENTER)
    text(slide, Inches(0.9), Inches(5.6), Inches(11.5), Inches(0.5),
         [[(s["footer"], 14, MUTED, False)]], align=PP_ALIGN.CENTER)


RENDER = {
    "title": render_title,
    "section": render_section,
    "bullets": render_bullets,
    "columns": render_columns,
    "table": render_table,
    "quote": render_quote,
    "closing": render_closing,
}

for s in SLIDES:
    slide = prs.slides.add_slide(BLANK)
    RENDER[s["type"]](slide, s)
    if s.get("notes"):
        slide.notes_slide.notes_text_frame.text = s["notes"]

prs.save("AI-Week-Claude-Code-Presentatie.pptx")
print("PPTX geschreven:", len(SLIDES), "slides")

# ---------------------------------------------------------------------------
# HTML rendering (zelfde inhoud)
# ---------------------------------------------------------------------------

def esc(t):
    return html.escape(t)


def html_slide(s):
    t = s["type"]
    if t == "title":
        return f"""<section class="slide title">
  <span class="kicker">{esc(s['kicker'])}</span>
  <h1>{esc(s['title'])}</h1>
  <p class="subtitle">{esc(s['subtitle'])}</p>
  <div class="rule"></div>
  <p class="footer">{esc(s['footer'])}</p>
</section>"""
    if t == "section":
        return f"""<section class="slide section">
  <div class="bignum">{esc(s['num'])}</div>
  <div class="sbar"></div>
  <h2>{esc(s['title'])}</h2>
  <p class="subtitle">{esc(s['subtitle'])}</p>
</section>"""
    if t == "bullets":
        items = "".join(
            f'<li><span class="dot"></span><div><span class="bhead">{esc(h)}</span><span class="bsub">{esc(sub)}</span></div></li>'
            for h, sub in s["bullets"]
        )
        return f"""<section class="slide content">
  <div class="hbar"></div><h3>{esc(s['title'])}</h3>
  <ul class="bullets">{items}</ul>
</section>"""
    if t == "columns":
        cols = ""
        for i, col in enumerate(s["columns"]):
            li = "".join(f"<li>{esc(x)}</li>" for x in col["items"])
            cols += f'<div class="card {"c1" if i==0 else "c2"}"><h4>{esc(col["head"])}</h4><ul>{li}</ul></div>'
        return f"""<section class="slide content">
  <div class="hbar"></div><h3>{esc(s['title'])}</h3>
  <div class="cols">{cols}</div>
</section>"""
    if t == "table":
        head = s["table"][0]
        body = s["table"][1:]
        thead = "".join(f"<th>{esc(c)}</th>" for c in head)
        rows = ""
        for r in body:
            cls = ' class="total"' if r is body[-1] else ""
            tds = "".join(f"<td>{esc(c)}</td>" for c in r)
            rows += f"<tr{cls}>{tds}</tr>"
        return f"""<section class="slide content">
  <div class="hbar"></div><h3>{esc(s['title'])}</h3>
  <table class="data"><thead><tr>{thead}</tr></thead><tbody>{rows}</tbody></table>
  <p class="highlight">{esc(s['highlight'])}</p>
  <p class="disclaimer">&#9432; {esc(s['disclaimer'])}</p>
</section>"""
    if t == "quote":
        return f"""<section class="slide quote">
  <p class="qtitle">{esc(s['title'])}</p>
  <blockquote>{esc(s['quote'])}</blockquote>
  <p class="attrib">{esc(s['attrib'])}</p>
</section>"""
    if t == "closing":
        return f"""<section class="slide closing">
  <span class="kicker">{esc(s['kicker'])}</span>
  <h1>{esc(s['title'])}</h1>
  <p class="subtitle">{esc(s['subtitle'])}</p>
  <p class="footer">{esc(s['footer'])}</p>
</section>"""
    return ""


slides_html = "\n".join(html_slide(s) for s in SLIDES)
total = len(SLIDES)

HTML = """<!DOCTYPE html>
<html lang="nl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>AI-Week met Claude Code — Presentatie</title>
<style>
:root{
  --bg:#0B1020; --bg2:#12182E; --card:#161E38; --line:#2A3355;
  --white:#F5F7FB; --muted:#9AA6C0; --accent:#7C6CFF; --accent2:#22D3EE;
}
*{box-sizing:border-box;margin:0;padding:0}
html,body{height:100%}
body{background:#05070f;font-family:"Segoe UI",system-ui,-apple-system,sans-serif;color:var(--white);overflow:hidden}
.deck{position:fixed;inset:0;display:flex;align-items:center;justify-content:center}
.slide{position:absolute;width:min(96vw,1280px);height:min(96vh,720px);
  border-radius:18px;overflow:hidden;padding:64px 72px;opacity:0;pointer-events:none;
  transform:translateX(40px) scale(.98);transition:opacity .45s ease,transform .45s ease;
  box-shadow:0 30px 80px rgba(0,0,0,.55);display:flex;flex-direction:column;justify-content:center}
.slide.active{opacity:1;pointer-events:auto;transform:none}
.slide.title,.slide.closing{background:radial-gradient(1200px 600px at 15% 10%,#1a2350,#0B1020);align-items:flex-start}
.slide.section,.slide.quote{background:linear-gradient(135deg,#141d3a,#0B1020)}
.slide.content{background:radial-gradient(1000px 700px at 85% 0%,#141c38,#0B1020)}
.kicker{color:var(--accent2);font-weight:700;letter-spacing:.18em;font-size:17px}
h1{font-size:60px;line-height:1.08;margin:18px 0 16px;font-weight:800;letter-spacing:-.02em}
.title h1{max-width:18ch}
.subtitle{color:var(--muted);font-size:25px;font-weight:400}
.title .rule{width:280px;height:2px;background:var(--line);margin:34px 0 16px}
.footer{color:var(--muted);font-size:15px}
.slide.title{border-left:8px solid var(--accent)}
.section .bignum{font-size:140px;font-weight:800;color:var(--accent);line-height:1;opacity:.95}
.section .sbar{width:80px;height:8px;background:var(--accent2);border-radius:6px;margin:14px 0 22px}
.section h2{font-size:48px;font-weight:800}
.section .subtitle{margin-top:10px;font-size:22px}
.hbar{width:80px;height:8px;background:var(--accent);border-radius:6px;margin-bottom:18px}
.content h3{font-size:36px;font-weight:800;margin-bottom:28px}
ul.bullets{list-style:none;display:flex;flex-direction:column;gap:20px}
ul.bullets li{display:flex;gap:18px;align-items:flex-start}
ul.bullets .dot{flex:0 0 auto;width:14px;height:14px;border-radius:4px;background:var(--accent2);margin-top:8px}
.bhead{display:block;font-size:22px;font-weight:700}
.bsub{display:block;color:var(--muted);font-size:17px;margin-top:3px}
.cols{display:grid;grid-template-columns:1fr 1fr;gap:28px;margin-top:6px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:28px 30px;position:relative;overflow:hidden}
.card:before{content:"";position:absolute;left:0;top:0;right:0;height:6px;background:var(--accent)}
.card.c2:before{background:var(--accent2)}
.card h4{font-size:23px;margin-bottom:18px;font-weight:800}
.card ul{list-style:none;display:flex;flex-direction:column;gap:13px}
.card li{position:relative;padding-left:26px;color:#D8DEEE;font-size:17.5px;line-height:1.35}
.card li:before{content:"\\25B8";position:absolute;left:0;color:var(--accent2);font-weight:700}
table.data{width:100%;border-collapse:collapse;font-size:18px;margin-top:4px}
table.data th{background:var(--accent);text-align:left;padding:14px 18px;font-weight:800}
table.data th:nth-child(n+2){text-align:center}
table.data td{padding:13px 18px;border-bottom:1px solid var(--line);color:#CFD6E8}
table.data td:nth-child(n+2){text-align:center}
table.data td:first-child{font-weight:600;color:var(--white)}
table.data tr.total td{background:var(--card);font-weight:800;color:var(--white);border-bottom:none}
.highlight{margin-top:26px;color:var(--accent2);font-size:24px;font-weight:800}
.disclaimer{margin-top:10px;color:var(--muted);font-size:14px}
.quote .qtitle{color:var(--accent2);font-weight:800;font-size:26px;margin-bottom:10px}
.quote blockquote{font-size:38px;line-height:1.3;font-weight:800;max-width:24ch;border:none}
.quote blockquote:before{content:"\\201C";color:var(--accent);font-size:120px;line-height:0;display:block;height:50px}
.quote .attrib{color:var(--muted);font-size:20px;margin-top:28px}
.closing{text-align:center;align-items:center;border-top:8px solid var(--accent);border-bottom:8px solid var(--accent2)}
.closing h1{font-size:52px;max-width:22ch}
.closing .subtitle{font-size:24px}
.hud{position:fixed;bottom:18px;right:24px;color:var(--muted);font-size:14px;z-index:10;
  background:rgba(11,16,32,.7);padding:7px 14px;border-radius:20px;border:1px solid var(--line)}
.progress{position:fixed;top:0;left:0;height:4px;background:linear-gradient(90deg,var(--accent),var(--accent2));z-index:10;transition:width .4s}
.hint{position:fixed;bottom:18px;left:24px;color:var(--muted);font-size:13px;z-index:10;opacity:.7}
@media print{
  body{overflow:visible;background:#fff}
  .deck{position:static;display:block}
  .slide{position:relative;opacity:1;transform:none;page-break-after:always;width:100%;height:100vh;border-radius:0;box-shadow:none;margin:0}
  .hud,.progress,.hint{display:none}
}
</style>
</head>
<body>
<div class="progress" id="prog"></div>
<div class="deck" id="deck">
__SLIDES__
</div>
<div class="hud"><span id="cur">1</span> / __TOTAL__</div>
<div class="hint">← → / spatie om te navigeren · F voor volledig scherm</div>
<script>
const slides=[...document.querySelectorAll('.slide')];
let i=0;
function show(n){
  i=Math.max(0,Math.min(slides.length-1,n));
  slides.forEach((s,k)=>s.classList.toggle('active',k===i));
  document.getElementById('cur').textContent=i+1;
  document.getElementById('prog').style.width=((i+1)/slides.length*100)+'%';
}
document.addEventListener('keydown',e=>{
  if(['ArrowRight','PageDown',' '].includes(e.key)){e.preventDefault();show(i+1);}
  else if(['ArrowLeft','PageUp'].includes(e.key)){e.preventDefault();show(i-1);}
  else if(e.key==='Home'){show(0);}
  else if(e.key==='End'){show(slides.length-1);}
  else if(e.key.toLowerCase()==='f'){if(!document.fullscreenElement)document.documentElement.requestFullscreen();else document.exitFullscreen();}
});
let sx=null;
document.addEventListener('touchstart',e=>sx=e.touches[0].clientX);
document.addEventListener('touchend',e=>{if(sx===null)return;const dx=e.changedTouches[0].clientX-sx;if(Math.abs(dx)>50)show(i+(dx<0?1:-1));sx=null;});
document.getElementById('deck').addEventListener('click',e=>{if(e.clientX>window.innerWidth*0.5)show(i+1);else show(i-1);});
show(0);
</script>
</body>
</html>"""

HTML = HTML.replace("__SLIDES__", slides_html).replace("__TOTAL__", str(total))
with open("AI-Week-Claude-Code-Presentatie.html", "w", encoding="utf-8") as f:
    f.write(HTML)
print("HTML geschreven:", total, "slides")
