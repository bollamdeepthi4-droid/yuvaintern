import argparse
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

REPO_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT = REPO_DIR / "Week1_Wireframe_to_Static_Page_Report.docx"
DEFAULT_SCREENSHOT_DIR = REPO_DIR / "screenshots"

SCREENSHOTS = [
    ("Desktop - 1440px", "screenshot-desktop.png", 6.0),
    ("Tablet - 768px", "screenshot-tablet.png", 4.0),
    ("Mobile - 375px", "screenshot-mobile.png", 2.2),
]


class ReportError(Exception):
    """Raised when the report cannot be built or written."""


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Build the Week 1 task report as a .docx file.")
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUTPUT,
                        help=f"path of the .docx file to write (default: {DEFAULT_OUTPUT})")
    parser.add_argument("-s", "--screenshot-dir", type=Path, default=DEFAULT_SCREENSHOT_DIR,
                        help=f"directory holding the screenshots (default: {DEFAULT_SCREENSHOT_DIR})")
    parser.add_argument("--allow-missing-screenshots", action="store_true",
                        help="warn instead of failing when a screenshot file is absent")
    return parser.parse_args(argv)


def build_report(screenshot_dir, allow_missing_screenshots=False):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    def h(text, level=1):
        doc.add_heading(text, level=level)

    def p(text, bold=False, italic=False):
        para = doc.add_paragraph()
        run = para.add_run(text)
        run.bold = bold
        run.italic = italic
        return para

    def bullets(items):
        for i in items:
            doc.add_paragraph(i, style="List Bullet")

    def numbers(items):
        for i in items:
            doc.add_paragraph(i, style="List Number")

    title = doc.add_heading("Week 1 Task Report: Transforming Wireframes into Static Web Pages", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("Project: Northwind Studio landing page  |  Deliverables: index.html, styles.css, this report")
    r.italic = True
    r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

    h("1. Objective", 1)
    p("The goal of this task was to convert a provided wireframe concept into a fully functional, responsive "
      "static web page using only HTML and CSS. The wireframe described a conventional marketing layout: a "
      "sticky header with a brand mark and primary navigation, a hero band with a headline, supporting copy, "
      "call-to-action buttons and a visual placeholder, a three-column services strip, a two-column content "
      "area pairing a list of work items with a supporting sidebar, a card-based insights row, a full-width "
      "call-to-action band with an email capture form, and a multi-column footer. No JavaScript was used; "
      "every interactive behaviour on the page is achieved with CSS alone.")

    h("2. Analysis of the Wireframe", 1)
    p("Before writing any markup I annotated the wireframe and named every region, mapping each grey box to "
      "the HTML landmark that best represents it. This mapping became the skeleton of the document and made "
      "the CSS predictable, because each visual region already had a semantic hook.")

    table = doc.add_table(rows=1, cols=3)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    hdr[0].text = "Wireframe region"
    hdr[1].text = "HTML element"
    hdr[2].text = "Layout technique"
    rows = [
        ("Top bar: logo + nav + CTA", "<header> + <nav>", "Flexbox, space-between, sticky positioning"),
        ("Hero: copy block + visual", "<section class=\"hero\">", "CSS Grid, 1.05fr / .95fr columns"),
        ("Services: three feature boxes", "<ul class=\"card-grid\"> + <li>", "Grid auto-fit with minmax(260px, 1fr)"),
        ("Work: list + right sidebar", "<article> list + <aside>", "Grid 2fr / 1fr, sticky sidebar"),
        ("Insights: three note cards", "<ul class=\"card-grid\">", "Same auto-fit grid, reused"),
        ("CTA band with email form", "<section class=\"cta\"> + <form>", "Grid 1fr / auto, flex form row"),
        ("Footer: four columns", "<footer> + <nav> groups", "Grid 2fr / 1fr / 1fr / 1fr"),
    ]
    for a, b, c in rows:
        cells = table.add_row().cells
        cells[0].text = a
        cells[1].text = b
        cells[2].text = c
    doc.add_paragraph()

    h("3. HTML Structure and Semantics", 1)
    p("The markup uses semantic elements rather than generic containers wherever a meaningful element exists. "
      "The page has exactly one <h1>, and headings descend in order so that assistive technology can build a "
      "correct outline. Specific decisions worth calling out:")
    bullets([
        "Landmarks: <header>, <nav>, <main>, <section>, <aside> and <footer> give screen-reader users a map of the page; each <nav> carries an aria-label so multiple navigations are distinguishable.",
        "Lists for lists: the services, insights and footer link groups are unordered lists, because they are collections of sibling items, not arbitrary boxes.",
        "Articles for self-contained items: each work item is an <article> with its own heading and metadata.",
        "The hero statistics use a description list (<dl>/<dt>/<dd>), which correctly expresses label-value pairs.",
        "The testimonial uses <blockquote> with a <footer> for attribution.",
        "A visually hidden skip link lets keyboard users jump straight to #main, and the email input has an associated (screen-reader-only) <label>.",
        "Decorative elements — the browser mock illustration, the icon glyphs and the striped thumbnails — are marked aria-hidden=\"true\" so they are not announced as content.",
    ])

    h("4. CSS Strategy and Organisation", 1)
    p("The stylesheet is organised into five clearly commented sections: design tokens, reset and base styles, "
      "layout helpers, components, and responsive rules. Reading order matches specificity order, so later "
      "rules never fight earlier ones and no !important hacks were needed apart from one deliberate override "
      "on the navigation CTA colour.")
    bullets([
        "Design tokens: custom properties define a colour ramp, a 4px-based spacing scale, radii, shadows and typography. Changing the brand colour is a one-line edit.",
        "Fluid typography: clamp() scales headings and body text between viewport bounds, which removes several breakpoints that would otherwise exist purely to resize text.",
        "Grid for page structure, Flexbox for component internals. Grid handles two-dimensional regions (hero, work layout, footer); Flexbox handles one-dimensional rows (header bar, button groups, form).",
        "Intrinsic card grid: repeat(auto-fit, minmax(260px, 1fr)) lets the card rows reflow from three columns to two to one with no media query at all.",
        "The container uses width: min(100% - 2.5rem, 1140px), giving consistent gutters at every width from one declaration.",
        "Reusable classes (.btn, .card, .panel, .section-head, .meta, .tag) keep the stylesheet small and consistent instead of styling each section separately.",
    ])

    h("5. Responsiveness", 1)
    p("The page was built mobile-friendly first in structure and then refined with three breakpoints, each "
      "added only where the layout actually broke rather than at arbitrary device widths:")
    numbers([
        "960px - the hero and the work section collapse from two columns to one, the hero illustration moves above the copy so the headline stays first on screen, and the sidebar stops being sticky.",
        "720px - the horizontal navigation becomes a toggleable stacked menu, work items lose their thumbnail column, and the CTA form goes full width.",
        "480px - the footer becomes a single column, buttons span the full width for comfortable tap targets, and the illustration grid halves its columns.",
    ])
    p("The navigation menu is driven by the CSS checkbox pattern: a visually hidden checkbox paired with a "
      "<label> hamburger toggles a max-height transition on the nav via the sibling combinator. This keeps the "
      "deliverable to pure HTML and CSS while still giving a working mobile menu. Layouts were verified at "
      "320px, 375px, 768px, 1024px and 1440px.")

    h("6. Challenges and How They Were Resolved", 1)
    challenges = [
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
    for name, text in challenges:
        para = doc.add_paragraph()
        para.add_run(name + ". ").bold = True
        para.add_run(text)

    h("7. Testing and Validation", 1)
    bullets([
        "Rendered and screenshotted at 1440x900, 768x1024 and 375x812 to confirm the layout matches the wireframe at each size.",
        "Checked keyboard navigation: skip link, visible focus rings on every interactive element, and logical tab order.",
        "Confirmed no horizontal scrollbar appears at 320px.",
        "Verified colour contrast for body text, muted text and button labels against their backgrounds.",
        "Honoured prefers-reduced-motion by disabling transitions and smooth scrolling for users who request it.",
    ])

    h("8. Screenshots", 1)
    for label, filename, width in SCREENSHOTS:
        path = screenshot_dir / filename
        cap = doc.add_paragraph()
        cap.add_run(label).bold = True
        if not path.is_file():
            if not allow_missing_screenshots:
                raise ReportError(
                    f"screenshot {path} is missing; pass --screenshot-dir to point at the "
                    "screenshots or --allow-missing-screenshots to build without it"
                )
            print(f"warning: screenshot {path} is missing, inserting a placeholder", file=sys.stderr)
            p(f"[Screenshot not available: {path}]", italic=True)
            continue
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        try:
            para.add_run().add_picture(str(path), width=Inches(width))
        except Exception as exc:
            detail = str(exc) or type(exc).__name__
            raise ReportError(f"could not embed screenshot {path}: {detail}") from exc

    h("9. Conclusion", 1)
    p("The finished page reproduces the wireframe's structure and hierarchy while remaining semantic, "
      "accessible and fully responsive with two files and no external dependencies. The most valuable lesson "
      "was that layout decisions made at the markup stage - naming regions and choosing the right element - "
      "make the CSS dramatically simpler, and that modern intrinsic layout tools (Grid auto-fit, clamp, min) "
      "replace most of the media queries a traditional breakpoint-driven approach would need.")

    return doc


def save_report(doc, output):
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output))
    except OSError as exc:
        raise ReportError(f"could not write report to {output}: {exc}") from exc


def main(argv=None):
    args = parse_args(argv)
    try:
        doc = build_report(args.screenshot_dir, args.allow_missing_screenshots)
        save_report(doc, args.output)
    except ReportError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    print(f"saved {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())