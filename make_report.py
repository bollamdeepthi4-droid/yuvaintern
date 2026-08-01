import os

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUTPUT_PATH = "/home/ubuntu/wireframe-site/Week1_Wireframe_to_Static_Page_Report.docx"

SCREENSHOTS = [
    ("Desktop - 1440px", "/home/ubuntu/wireframe-site/screenshot-desktop.png", 6.0),
    ("Tablet - 768px", "/home/ubuntu/wireframe-site/screenshot-tablet.png", 4.0),
    ("Mobile - 375px", "/home/ubuntu/wireframe-site/screenshot-mobile.png", 2.2),
]

ANALYSIS_ROWS = [
    ("Top bar: logo + nav + CTA", "<header> + <nav>", "Flexbox, space-between, sticky positioning"),
    ("Hero: copy block + visual", "<section class=\"hero\">", "CSS Grid, 1.05fr / .95fr columns"),
    ("Services: three feature boxes", "<ul class=\"card-grid\"> + <li>", "Grid auto-fit with minmax(260px, 1fr)"),
    ("Work: list + right sidebar", "<article> list + <aside>", "Grid 2fr / 1fr, sticky sidebar"),
    ("Insights: three note cards", "<ul class=\"card-grid\">", "Same auto-fit grid, reused"),
    ("CTA band with email form", "<section class=\"cta\"> + <form>", "Grid 1fr / auto, flex form row"),
    ("Footer: four columns", "<footer> + <nav> groups", "Grid 2fr / 1fr / 1fr / 1fr"),
]

CHALLENGES = [
    ("Sticky header overlapping anchor targets",
     "Jumping to an in-page section hid the section title behind the sticky header. Resolved by keeping a "
     "--header-h token and offsetting the sticky sidebar by that value, and by giving sections generous "
     "vertical padding so headings clear the bar."),
    ("Too many breakpoints in the first draft",
     "The initial stylesheet had six media queries, mostly to resize text and re-column cards. Replacing "
     "fixed font sizes with clamp() and fixed card columns with auto-fit/minmax cut this to three."),
    ("A mobile menu without JavaScript",
     "The brief allows only HTML and CSS. The checkbox-plus-label toggle solved it; animating max-height "
     "rather than height keeps the transition smooth without knowing the menu's final size."),
    ("Long-word overflow in grid columns",
     "Grid items refused to shrink below their content and caused horizontal scrolling. Using "
     "minmax(0, 2fr) instead of 2fr for the work layout columns fixed the implicit min-width: auto issue."),
    ("Contrast on tinted backgrounds",
     "The muted grey used for secondary copy failed AA contrast on the tinted hero. The token was darkened "
     "to #64748b and the dark testimonial panel was given light text, bringing all text to at least 4.5:1."),
    ("Keeping the illustration image-free",
     "No assets were supplied with the wireframe, so the hero visual is a pure-CSS browser mock built from "
     "gradients, borders and grid, and the work thumbnails use a repeating-linear-gradient hatch. This "
     "keeps the page dependency-free and fast."),
]


def make_document():
    """Create a Document with the report's default Normal style applied."""
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    return doc


def h(doc, text, level=1):
    return doc.add_heading(text, level=level)


def p(doc, text, bold=False, italic=False):
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    return para


def bullets(doc, items):
    for i in items:
        doc.add_paragraph(i, style="List Bullet")


def numbers(doc, items):
    for i in items:
        doc.add_paragraph(i, style="List Number")


def add_analysis_table(doc, rows=ANALYSIS_ROWS):
    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text = "Wireframe region"
    hdr[1].text = "HTML element"
    hdr[2].text = "Layout technique"
    for a, b, c in rows:
        cells = table.add_row().cells
        cells[0].text = a
        cells[1].text = b
        cells[2].text = c
    return table


def add_challenges(doc, challenges=CHALLENGES):
    for name, text in challenges:
        para = doc.add_paragraph()
        para.add_run(name + ". ").bold = True
        para.add_run(text)


def add_screenshots(doc, screenshots=SCREENSHOTS):
    """Add screenshot figures, skipping any whose image file is missing."""
    added = []
    for label, path, width in screenshots:
        if not os.path.exists(path):
            continue
        cap = doc.add_paragraph()
        cap.add_run(label).bold = True
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.add_run().add_picture(path, width=Inches(width))
        added.append(label)
    return added


def build_report(doc=None):
    if doc is None:
        doc = make_document()

    title = doc.add_heading("Week 1 Task Report: Transforming Wireframes into Static Web Pages", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("Project: Northwind Studio landing page  |  Deliverables: index.html, styles.css, this report")
    r.italic = True
    r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

    h(doc, "1. Objective", 1)
    p(doc, "The goal of this task was to convert a provided wireframe concept into a fully functional, responsive "
      "static web page using only HTML and CSS. The wireframe described a conventional marketing layout: a "
      "sticky header with a brand mark and primary navigation, a hero band with a headline, supporting copy, "
      "call-to-action buttons and a visual placeholder, a three-column services strip, a two-column content "
      "area pairing a list of work items with a supporting sidebar, a card-based insights row, a full-width "
      "call-to-action band with an email capture form, and a multi-column footer. No JavaScript was used; "
      "every interactive behaviour on the page is achieved with CSS alone.")

    h(doc, "2. Analysis of the Wireframe", 1)
    p(doc, "Before writing any markup I annotated the wireframe and named every region, mapping each grey box to "
      "the HTML landmark that best represents it. This mapping became the skeleton of the document and made "
      "the CSS predictable, because each visual region already had a semantic hook.")
    add_analysis_table(doc)
    doc.add_paragraph()

    h(doc, "3. HTML Structure and Semantics", 1)
    p(doc, "The markup uses semantic elements rather than generic containers wherever a meaningful element exists. "
      "The page has exactly one <h1>, and headings descend in order so that assistive technology can build a "
      "correct outline. Specific decisions worth calling out:")
    bullets(doc, [
        "Landmarks: <header>, <nav>, <main>, <section>, <aside> and <footer> give screen-reader users a map of the page; each <nav> carries an aria-label so multiple navigations are distinguishable.",
        "Lists for lists: the services, insights and footer link groups are unordered lists, because they are collections of sibling items, not arbitrary boxes.",
        "Articles for self-contained items: each work item is an <article> with its own heading and metadata.",
        "The hero statistics use a description list (<dl>/<dt>/<dd>), which correctly expresses label-value pairs.",
        "The testimonial uses <blockquote> with a <footer> for attribution.",
        "A visually hidden skip link lets keyboard users jump straight to #main, and the email input has an associated (screen-reader-only) <label>.",
        "Decorative elements — the browser mock illustration, the icon glyphs and the striped thumbnails — are marked aria-hidden=\"true\" so they are not announced as content.",
    ])

    h(doc, "4. CSS Strategy and Organisation", 1)
    p(doc, "The stylesheet is organised into five clearly commented sections: design tokens, reset and base styles, "
      "layout helpers, components, and responsive rules. Reading order matches specificity order, so later "
      "rules never fight earlier ones and no !important hacks were needed apart from one deliberate override "
      "on the navigation CTA colour.")
    bullets(doc, [
        "Design tokens: custom properties define a colour ramp, a 4px-based spacing scale, radii, shadows and typography. Changing the brand colour is a one-line edit.",
        "Fluid typography: clamp() scales headings and body text between viewport bounds, which removes several breakpoints that would otherwise exist purely to resize text.",
        "Grid for page structure, Flexbox for component internals. Grid handles two-dimensional regions (hero, work layout, footer); Flexbox handles one-dimensional rows (header bar, button groups, form).",
        "Intrinsic card grid: repeat(auto-fit, minmax(260px, 1fr)) lets the card rows reflow from three columns to two to one with no media query at all.",
        "The container uses width: min(100% - 2.5rem, 1140px), giving consistent gutters at every width from one declaration.",
        "Reusable classes (.btn, .card, .panel, .section-head, .meta, .tag) keep the stylesheet small and consistent instead of styling each section separately.",
    ])

    h(doc, "5. Responsiveness", 1)
    p(doc, "The page was built mobile-friendly first in structure and then refined with three breakpoints, each "
      "added only where the layout actually broke rather than at arbitrary device widths:")
    numbers(doc, [
        "960px - the hero and the work section collapse from two columns to one, the hero illustration moves above the copy so the headline stays first on screen, and the sidebar stops being sticky.",
        "720px - the horizontal navigation becomes a toggleable stacked menu, work items lose their thumbnail column, and the CTA form goes full width.",
        "480px - the footer becomes a single column, buttons span the full width for comfortable tap targets, and the illustration grid halves its columns.",
    ])
    p(doc, "The navigation menu is driven by the CSS checkbox pattern: a visually hidden checkbox paired with a "
      "<label> hamburger toggles a max-height transition on the nav via the sibling combinator. This keeps the "
      "deliverable to pure HTML and CSS while still giving a working mobile menu. Layouts were verified at "
      "320px, 375px, 768px, 1024px and 1440px.")

    h(doc, "6. Challenges and How They Were Resolved", 1)
    add_challenges(doc)

    h(doc, "7. Testing and Validation", 1)
    bullets(doc, [
        "Rendered and screenshotted at 1440x900, 768x1024 and 375x812 to confirm the layout matches the wireframe at each size.",
        "Checked keyboard navigation: skip link, visible focus rings on every interactive element, and logical tab order.",
        "Confirmed no horizontal scrollbar appears at 320px.",
        "Verified colour contrast for body text, muted text and button labels against their backgrounds.",
        "Honoured prefers-reduced-motion by disabling transitions and smooth scrolling for users who request it.",
    ])

    h(doc, "8. Screenshots", 1)
    add_screenshots(doc)

    h(doc, "9. Conclusion", 1)
    p(doc, "The finished page reproduces the wireframe's structure and hierarchy while remaining semantic, "
      "accessible and fully responsive with two files and no external dependencies. The most valuable lesson "
      "was that layout decisions made at the markup stage - naming regions and choosing the right element - "
      "make the CSS dramatically simpler, and that modern intrinsic layout tools (Grid auto-fit, clamp, min) "
      "replace most of the media queries a traditional breakpoint-driven approach would need.")

    return doc


def main(output_path=OUTPUT_PATH):
    doc = build_report()
    doc.save(output_path)
    print("saved")
    return output_path


if __name__ == "__main__":
    main()
