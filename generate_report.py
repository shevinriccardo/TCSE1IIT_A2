"""
generate_report.py
------------------
Generates the Web Assessment Report for TCSE1IIT Assignment 2 as a .docx file.

Requirements:
    pip install python-docx

Usage:
    python generate_report.py
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime
import os


# ── helpers ──────────────────────────────────────────────────────────────────

def set_font(run, name="Calibri", size=11, bold=False, italic=False, colour=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if colour:
        run.font.color.rgb = RGBColor(*colour)


def heading(doc, text, level=1):
    """Add a styled heading paragraph."""
    p = doc.add_heading(text, level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    # tint the heading blue to match the portfolio colour scheme
    for run in p.runs:
        run.font.color.rgb = RGBColor(11, 95, 255)
    return p


def body(doc, text, indent=False):
    """Add a normal body paragraph."""
    p = doc.add_paragraph(text)
    p.style = doc.styles["Normal"]
    if indent:
        p.paragraph_format.left_indent = Cm(1)
    return p


def bullet(doc, text):
    """Add a bullet-point paragraph."""
    p = doc.add_paragraph(text, style="List Bullet")
    return p


def add_horizontal_rule(doc):
    """Insert a thin horizontal line."""
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "CCCCCC")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def add_link(doc, display_text, url):
    """Add a paragraph containing a plain-text URL (docx hyperlink support is limited)."""
    p = doc.add_paragraph()
    run = p.add_run(f"{display_text}: ")
    set_font(run, bold=True)
    link_run = p.add_run(url)
    set_font(link_run, colour=(11, 95, 255))
    link_run.font.underline = True
    return p


# ── main ─────────────────────────────────────────────────────────────────────

def build_report():
    doc = Document()

    # ── page margins ──
    section = doc.sections[0]
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(2.8)
    section.right_margin  = Cm(2.8)

    # ── cover / identification block ──────────────────────────────────────────
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run("Web Assessment Report")
    set_font(run, size=22, bold=True, colour=(11, 95, 255))

    doc.add_paragraph()  # spacer

    info_table = doc.add_table(rows=3, cols=2)
    info_table.style = "Table Grid"
    labels = ["Full Name", "Student ID", "Subject Code"]
    values = ["Shevin Fernando", "YOUR_STUDENT_ID", "TCSE1IIT"]
    for i, (lbl, val) in enumerate(zip(labels, values)):
        cells = info_table.rows[i].cells
        cells[0].text = lbl
        cells[1].text = val
        for cell in cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.font.name = "Calibri"
                    run.font.size = Pt(11)
        cells[0].paragraphs[0].runs[0].bold = True

    doc.add_paragraph()  # spacer

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = meta.add_run(f"Date: {datetime.date.today().strftime('%d %B %Y')}")
    set_font(r, size=10, italic=True, colour=(100, 100, 100))

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 1. Introduction & Design Choices ──────────────────────────────────────
    heading(doc, "1. Introduction and Design Choices", level=1)

    body(doc, (
        "This report documents the design and development of my personal portfolio website, "
        "created as part of the TCSE1IIT Assignment 2. The website serves as a digital résumé "
        "and showcase of my IT skills, projects, and ambitions. All code and design were "
        "written from scratch using HTML and CSS, with a small amount of JavaScript for "
        "form validation."
    ))

    heading(doc, "Design Philosophy", level=2)
    body(doc, (
        "The overall aesthetic is clean, professional, and minimal — inspired by modern "
        "developer portfolios. A consistent blue accent colour (#0B5FFF) was chosen because "
        "it communicates trust and technical competence, while the light grey background "
        "(#F4F7FB) keeps the reading experience comfortable. The Inter typeface (Google Fonts) "
        "was selected for its excellent screen legibility at small sizes."
    ))

    heading(doc, "Layout Decisions", level=2)
    bullet(doc, "Sticky navigation bar: keeps page links accessible at all times without scrolling back to the top.")
    bullet(doc, "Hero section on the home page: a large welcome area with a profile photo grabs attention immediately.")
    bullet(doc, "Card-based content sections: each piece of information is grouped in a white card with a subtle shadow, creating clear visual hierarchy on the light grey page background.")
    bullet(doc, "Two-column contact form: makes efficient use of horizontal space on wider screens while collapsing to a single column on mobile.")
    bullet(doc, "Footer with social icons: replaces text links with icon buttons, reducing clutter and conforming to common web conventions.")

    heading(doc, "Colour Scheme", level=2)
    bullet(doc, "Primary blue (#0B5FFF) — accent, buttons, active nav items, headings.")
    bullet(doc, "Light blue (#7AB2FF) — gradient highlights, skill bars.")
    bullet(doc, "Off-white background (#F4F7FB) — reduces eye strain versus pure white.")
    bullet(doc, "Dark navy text (#0F172A) — high contrast, WCAG AA compliant.")
    bullet(doc, "Muted grey (#475569) — secondary text, meta information.")
    bullet(doc, "Error red (#EF4444) — form validation error messages.")
    bullet(doc, "Success green (#16A34A) — form submission success message.")

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 2. Pages ──────────────────────────────────────────────────────────────
    heading(doc, "2. Pages Included", level=1)

    pages = [
        ("Home (index.html)", (
            "The landing page. Features a full-width hero section with my profile photo, "
            "a short introduction, and two call-to-action buttons (See My Work / Resume). "
            "Below the hero: a featured project card, three highlight articles summarising "
            "my goals and achievements, and a dedicated Contact Me form with JavaScript "
            "validation. This page is intentionally more visual and engaging than the others."
        )),
        ("About (about.html)", (
            "An extended biography page. Includes my profile photo alongside the introductory "
            "paragraph, three information cards (ambitions, achievements, interests), and an "
            "Unsplash image of a coding workspace to add visual interest."
        )),
        ("Projects (projects.html)", (
            "A grid of eight project cards, each with a title, description, technology tags, "
            "and a link button. A cybersecurity-themed banner image sits above the grid to "
            "set the context. Projects range from a React dashboard and REST API to a "
            "deliberately vulnerable web app for security practice."
        )),
        ("Resume (resume.html)", (
            "A structured résumé showing education, selected projects, and technical skills. "
            "A gradient header card displays my name and role with a Download PDF button. "
            "Skills are displayed as pill-style tags grouped by category."
        )),
        ("Skills (skills.html)", (
            "Visual skill bars grouped into four categories: Languages, Security, Dev Tools, "
            "and Networking. Each bar shows the skill name, a percentage label, and an "
            "animated fill bar, giving recruiters a quick visual overview of my proficiency."
        )),
        ("Interests (interests.html)", (
            "Three interest cards covering security / CTFs, hobbies (photography, reading), "
            "and learning goals. A landscape photography image sourced from Unsplash illustrates "
            "the photography hobby authentically."
        )),
    ]

    for page_name, description in pages:
        heading(doc, page_name, level=2)
        body(doc, description)

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 3. Functionality ──────────────────────────────────────────────────────
    heading(doc, "3. Functionality and JavaScript", level=1)

    body(doc, (
        "All pages include a small inline script that dynamically writes the current year "
        "into the footer copyright notice (document.getElementById('year').textContent = "
        "new Date().getFullYear()). This ensures the copyright date is always accurate "
        "without manually updating it."
    ))

    heading(doc, "Contact Form Validation (JavaScript)", level=2)
    body(doc, (
        "The contact form on the home page uses client-side JavaScript validation. "
        "On submission the script checks:"
    ))
    bullet(doc, "Name — must not be empty.")
    bullet(doc, "Email — must match the pattern user@domain.tld using a regular expression.")
    bullet(doc, "Subject — must not be empty.")
    bullet(doc, "Message — must not be empty.")
    body(doc, (
        "If any field fails validation, an inline error message appears beneath that field "
        "and a red border is applied using the .input-error CSS class. The form is prevented "
        "from resetting until every field passes. On success, a green confirmation message "
        "is displayed and the form fields are cleared. Because the site is hosted on "
        "Cloudflare Pages (static hosting), no server-side processing or email delivery "
        "is implemented — the validation is purely a front-end demonstration."
    ))

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 4. Usability and Structure ────────────────────────────────────────────
    heading(doc, "4. Usability and Page Structure", level=1)

    body(doc, "Every page follows the same structural template:")
    bullet(doc, "Header — sticky top bar with the site logo (name) and navigation links.")
    bullet(doc, "Navigation Bar — seven links (Home, About, Projects, Resume, Skills, Interests, Contact). The active page link is highlighted.")
    bullet(doc, "Page Banner — gradient bar below the header on inner pages, containing the page title and a short subtitle.")
    bullet(doc, "Main Body — the primary content area, constrained to a max-width of 1100 px and centred.")
    bullet(doc, "Footer — dark navy background with copyright text and four social media icon buttons (LinkedIn, GitHub, Instagram, TikTok), each linking to the respective platform homepage.")

    heading(doc, "Images", level=2)
    bullet(doc, "images/shevin.jpeg — personal photo used in the hero (index.html) and about page intro.")
    bullet(doc, "Unsplash — three photos sourced under the Unsplash Licence (free to use, no attribution required but credited anyway):")
    bullet(doc, "  Coding workspace — about.html (photo by Ilya Pavlov)")
    bullet(doc, "  Cybersecurity banner — projects.html (photo by Markus Spiske)")
    bullet(doc, "  Landscape photography — interests.html (photo by Samuel Ferrara)")

    heading(doc, "Responsive Design", level=2)
    body(doc, (
        "The CSS uses CSS Grid with auto-fill / minmax() columns so cards reflow naturally "
        "on smaller screens. A @media (max-width: 768px) block handles the header, hero, "
        "and form layout for mobile devices. No JavaScript or external framework is required "
        "for responsiveness."
    ))

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 5. Coding Practices ───────────────────────────────────────────────────
    heading(doc, "5. Good Coding Practices", level=1)

    bullet(doc, "All CSS is in a single external file (styles.css) — no inline styles except where a dynamic width value is required (skill bar fill).")
    bullet(doc, "CSS custom properties (variables) are declared in :root for colours, making the theme easy to adjust.")
    bullet(doc, "Semantic HTML5 elements are used throughout (<header>, <nav>, <main>, <footer>, <section>, <article>).")
    bullet(doc, "ARIA labels are added to icon-only links in the footer so screen readers announce the destination.")
    bullet(doc, "rel=\"noopener\" is added to all external target=\"_blank\" links to prevent tab-napping.")
    bullet(doc, "Form inputs use proper type attributes (type=\"email\") so browsers can offer native validation hints alongside the JavaScript validation.")
    bullet(doc, "Code is consistently indented with 2 spaces and logically grouped with comments.")

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── 6. Deployment Links ───────────────────────────────────────────────────
    heading(doc, "6. Deployment Links", level=1)

    body(doc, "Replace the placeholder URLs below with your actual links once deployed.")

    add_link(doc, "GitHub Repository", "https://github.com/YOUR_USERNAME/YOUR_REPO")
    add_link(doc, "Cloudflare Pages (live site)", "https://your-project.pages.dev")

    doc.add_paragraph()
    body(doc, (
        "Source control: all files were committed and pushed to the GitHub repository. "
        "Cloudflare Pages was connected to the repository and configured to deploy from "
        "the root directory with no build command, since the project is plain HTML/CSS."
    ))

    add_horizontal_rule(doc)
    doc.add_paragraph()

    # ── footer note ───────────────────────────────────────────────────────────
    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = note.add_run("End of Report")
    set_font(r, size=9, italic=True, colour=(150, 150, 150))

    # ── save ──────────────────────────────────────────────────────────────────
    output_file = "Web_Assessment_Report.docx"
    doc.save(output_file)
    print(f"Report saved: {os.path.abspath(output_file)}")


if __name__ == "__main__":
    build_report()
