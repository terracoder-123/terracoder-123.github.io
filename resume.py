#!/usr/bin/env python3
"""Build Althaf's resume as a .docx, optionally tailored to one job.

  python3 resume.py out.docx                 # the standard resume
  python3 resume.py out.docx tailor.json     # tailored version

tailor.json may set any of:
  "headline":  line under the name
  "summary":   professional summary paragraph
  "skills":    [["Label", "values"], ...]
  "projects":  ordered keys from PROJECTS, e.g. ["sysadmin", "jarvis", "capstone"]
  "variant":   "data" or "it" (picks project bullet wording)
  "drop_alevel": true to leave out the school entry (saves space)

Only facts from Althaf's own resume and portfolio are used. The phone number is
read from the APPLICANT_PHONE environment variable so it never lands in the repo.
"""

import json
import os
import sys

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Twips

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x74, 0xB5)
GREY = RGBColor(0x55, 0x55, 0x55)
TEXT_WIDTH = Twips(11906 - 2 * 1000)

CONTACT = ["Clayton South, VIC, Australia", "althafrismy01@gmail.com", "linkedin.com/in/althaf-rismy-9149b8447"]
HEADLINE = "Data Analyst | Data Science Researcher"
SUMMARY = ("Results-oriented Data Analyst currently completing a Master by Research (Data Analytics) at MIT Australia. "
           "Experienced in applying advanced analytical methods, graph-based modelling, and AI-driven solutions to real-world "
           "problems. Proven ability to translate complex datasets into actionable business insights. Adept collaborator with a "
           "strong foundation in Python, SQL, and data visualisation. Full-time working rights in Australia.")
EDUCATION = [
    ("Master by Research – Data Analytics", "Mar 2026 – Present", "Melbourne Institute of Technology (MIT), Melbourne VIC"),
    ("Bachelor of Data Analytics", "Mar 2023 – Dec 2025", "Melbourne Institute of Technology (MIT), Melbourne VIC"),
    ("Undergraduate Diploma – Bachelor of Science in IT (Data Science)", "2021 – 2022", "SLIIT, Sri Lanka"),
    ("Advanced Level – Physical Science Stream", "2008 – 2020", "Zahira College, Colombo, Sri Lanka"),
]
SKILLS = [
    ("Programming & Analysis", "Python (Advanced), SQL / MySQL, SQLite, Java, C, C++"),
    ("Data & Analytics", "pandas, NumPy, scikit-learn, Matplotlib, Seaborn, Plotly; statistical analysis, data cleaning, exploratory analysis"),
    ("Databases & Modelling", "MySQL, SQLite, Neo4j, ArangoDB; relational and graph data modelling, query optimisation"),
    ("Infrastructure & Systems", "Windows Server 2022, Active Directory, DNS, DHCP, backup server configuration"),
    ("Productivity & Tools", "Microsoft Office Suite (Word, Excel, PowerPoint); Flask, FastAPI, REST APIs; GitHub"),
]
PROJECTS = {
    "capstone": ("Graph Representation of Personal & Criminal Networks", "Jul 2024 – Jul 2025", "MIT Australia – Capstone Research Project", {
        "data": ["Conducted Social Network Analysis (SNA) to identify structural patterns and relationships in complex criminal datasets.",
                 "Implemented Neo4j and ArangoDB for network modelling and visualisation.",
                 "Applied community detection algorithms and centrality measures (degree, betweenness, closeness) to identify influential nodes."]}),
    "moviegraph": ("MovieGraph – Graph-Based Movie Discovery & Recommendation System", "2024 – 2025", "MIT Australia", {
        "data": ["Designed a graph-based system modelling relationships between movies, actors, directors, and genres.",
                 "Built backend services using Python (Flask) and integrated live data via the TMDb API.",
                 "Developed an interactive visualisation interface using Vis.js and implemented pathfinding algorithms for a foundational recommendation engine."]}),
    "sysadmin": ("System Administration & Infrastructure Design – XYZ Tech Solutions", "Mar 2024", "MIT Australia", {
        "data": ["Designed a scalable IT infrastructure using Windows Server 2022 Datacenter Edition.",
                 "Configured and managed DNS, DHCP, Active Directory, and a dedicated backup server."],
        "it": ["Designed a scalable IT infrastructure using Windows Server 2022 Datacenter Edition.",
               "Configured Active Directory for user accounts and access, DNS and DHCP for network services, and a dedicated backup server for recovery."]}),
    "jarvis": ("J.A.R.V.I.S. – Voice-First Multi-Modal AI Assistant", "", "Personal Project", {
        "data": ["Architected a modular Python assistant with speech input/output, computer vision, persistent memory, real-time Plotly analytics and an MCP server exposing 35+ tools.",
                 "Engineered a four-provider LLM cascade with per-model cooldowns so it keeps running across service quota limits."],
        "it": ["Built a modular Python assistant (FastAPI, Socket.IO, SQLite) integrating 35+ tools, with ~2.5 s voice round-trips.",
               "Diagnosed failures across components and engineered a four-provider fallback cascade so it stays available when external services hit their limits."]}),
}
SIMULATIONS = [
    ("Introduction to Data Science Job Simulation", "Feb 2025", "Commonwealth Bank via Forage",
     ["Built data engineering pipelines to aggregate and extract insights, optimising data-driven decision-making.",
      "Applied data anonymisation techniques to ensure privacy compliance."]),
    ("BCG GenAI Job Simulation", "Mar 2025", "Boston Consulting Group (BCG) via Forage",
     ["Developed an AI-powered financial chatbot using Python and the pandas library.",
      "Interpreted financial data from 10-K/10-Q reports using rule-based logic to deliver user-friendly financial insights."]),
]
CERTIFICATIONS = [
    "Web Development – Web Design for Beginners  |  University of Moratuwa  |  Oct 2022  |  Credential ID: ejuZggL9W0",
    "Python for Beginners  |  University of Moratuwa  |  Mar 2022",
]


def run(p, text, size=10, bold=False, italic=False, color=None):
    r = p.add_run(text)
    r.font.name = "Calibri"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    if color:
        r.font.color.rgb = color
    return r


def para(doc, before=0, after=0, style=None):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.05
    return p


def rule(p, color="2E74B5", size="8"):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in {"w:val": "single", "w:color": color, "w:sz": size, "w:space": "3"}.items():
        b.set(qn(k), v)
    bdr.append(b)
    pPr.insert(0, bdr)


def heading(doc, text):
    p = para(doc, before=10, after=5)
    run(p, text.upper(), size=11, bold=True, color=NAVY)
    rule(p)


def entry(doc, title, date, sub, bullets=()):
    p = para(doc, before=5, after=0)
    p.paragraph_format.tab_stops.add_tab_stop(TEXT_WIDTH, WD_TAB_ALIGNMENT.RIGHT)
    run(p, title, size=10.5, bold=True)
    if date:
        run(p, "\t")
        run(p, date, size=9.5, italic=True, color=GREY)
    s = para(doc, after=1)
    run(s, sub, size=9.5, bold=True, color=BLUE)
    for b in bullets:
        bp = para(doc, after=0, style="List Bullet")
        run(bp, b, size=10)


def build(path, tailor=None):
    t = tailor or {}
    variant = t.get("variant", "data")
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Twips(11906), Twips(16838)
    sec.top_margin = sec.bottom_margin = Twips(900)
    sec.left_margin = sec.right_margin = Twips(1000)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    doc.core_properties.author = "Althaf Rismy"
    doc.core_properties.title = "Althaf Rismy – Resume"

    run(para(doc), "Althaf Rismy", size=20, bold=True, color=NAVY)
    run(para(doc, after=2), t.get("headline", HEADLINE), size=10.5, italic=True, color=BLUE)
    phone = os.environ.get("APPLICANT_PHONE", "").strip()
    contact = "  |  ".join([phone] + CONTACT[1:] + CONTACT[:1] if phone else CONTACT[1:] + CONTACT[:1])
    c = para(doc, after=2)
    run(c, contact, size=9, color=GREY)
    rule(c, color="1F3864", size="10")

    heading(doc, "Professional Summary")
    sp = para(doc, after=0)
    sp.alignment = 3  # justify
    run(sp, t.get("summary", SUMMARY))

    heading(doc, "Education")
    for i, (title, date, school) in enumerate(EDUCATION):
        if i == 3 and t.get("drop_alevel"):
            continue
        entry(doc, title, date, school)

    heading(doc, "Technical Skills")
    for label, value in t.get("skills", SKILLS):
        p = para(doc, after=1)
        run(p, label + ":  ", bold=True)
        run(p, value)

    heading(doc, "Key Projects")
    for key in t.get("projects", ["capstone", "moviegraph", "sysadmin", "jarvis"]):
        title, date, sub, bullets = PROJECTS[key]
        entry(doc, title, date, sub, bullets.get(variant) or bullets["data"])

    heading(doc, "Professional Development – Job Simulations (Forage)")
    for title, date, sub, bullets in SIMULATIONS:
        entry(doc, title, date, sub, bullets)

    heading(doc, "Certifications")
    for line in CERTIFICATIONS:
        run(para(doc, after=1), line)

    heading(doc, "Volunteering & Community Involvement")
    entry(doc, "Member", "Ongoing", "Lions Club International",
          ["Contributed to community service initiatives and social impact programs through Lions Club International."])

    heading(doc, "Referees")
    run(para(doc), "Available upon request.")
    doc.save(path)
    return path


if __name__ == "__main__":
    if len(sys.argv) not in (2, 3):
        sys.exit(__doc__)
    tailor = json.load(open(sys.argv[2])) if len(sys.argv) == 3 else None
    print(build(sys.argv[1], tailor))
