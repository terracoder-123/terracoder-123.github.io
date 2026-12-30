#!/usr/bin/env python3
"""Build Althaf's resume as a .docx, optionally tailored to one job.

  python3 resume.py out.docx                 # the standard resume
  python3 resume.py out.docx tailor.json     # tailored version

tailor.json may set any of:
  "headline":  line under the name
  "summary":   professional summary paragraph
  "skills":    [["Label", "values"], ...]
  "projects":  ordered keys from PROJECTS, e.g. ["sysadmin", "fxplanner", "aiskills"]
  "variant":   "data" or "it" (picks project bullet wording)
  "drop_alevel": true to leave out the school entry (saves space)
  "certs_first": true to put Certifications straight after Education (page 1)
  "bullets":   {"project key": ["...", ...]} to reword one project for this job

Only facts from Althaf's own resume and portfolio are used. The phone number is
read from the APPLICANT_PHONE environment variable so it never lands in the repo.
"""

import json
import os
import sys

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Twips

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x74, 0xB5)
GREY = RGBColor(0x55, 0x55, 0x55)
TEXT_WIDTH = Twips(11906 - 2 * 1000)

CONTACT = ["Clayton South, VIC", "althafrismy01@gmail.com", "linkedin.com/in/althaf-rismy-9149b8447", "terracoder-123.github.io"]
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
    ("Data & Analytics", "pandas, NumPy, scikit-learn, PyTorch Geometric, XGBoost, Tableau, Matplotlib, Seaborn, Plotly; statistical analysis, data cleaning, exploratory analysis"),
    ("Databases & Modelling", "MySQL, SQLite, Neo4j, ArangoDB; relational and graph data modelling, query optimisation"),
    ("Cloud & Data Platforms", "Snowflake, Microsoft Fabric, Microsoft Azure, Databricks (fundamentals)"),
    ("Infrastructure & Systems", "Windows Server 2022, Linux, Active Directory, DNS, DHCP, backup server configuration"),
    ("AI & LLM Tools", "Claude, Model Context Protocol (MCP) servers, LLM API integration, prompt engineering"),
    ("Productivity & Tools", "Microsoft Office Suite (Word, Excel, PowerPoint); Flask, FastAPI, REST APIs, React, JavaScript, Firebase; Git, GitHub Actions"),
]
# Shown as clickable links next to the project, and wherever a letter mentions them.
LINKS = {
    "fxplanner": "fx-payment-planner-afd7.web.app",
    "aiskills": "ai-skills-lab.online/learn",
    "gnnchurn": "github.com/terracoder-123/gnn-churn-portfolio",
    "jarvis": "github.com/terracoder-123/jarvis",
}
PROJECTS = {
    "fxplanner": ("FX Payment Planner by Althaf Rismy – Currency Planning Web App", "2026 – Present", "Personal Project", {
        "data": ["Built and launched a live web app that helps importers decide when to buy foreign currency for supplier invoices, and shows the margin their bank charges.",
                 "Backtested its buying plans on 10+ years of daily exchange rates, and tested extra signals on both halves of the history before using any.",
                 "Built with Python (FastAPI, NumPy), React and Firebase, with scheduled data jobs, 100+ automated tests and GitHub Actions."],
        "it": ["Built and run a live web app (Python FastAPI, React, Firebase) that helps importers plan foreign currency payments.",
               "Manage user access, scheduled daily jobs, email alerts, daily database backups with a documented restore process, and deployments through GitHub Actions."]}),
    "aiskills": ("AI Skills Lab – Free Course on Safe AI & Better Prompts", "2026", "Personal Project", {
        "data": ["Built and launched a free online course on using AI safely and writing better prompts: 24 lessons across 4 levels with 72 quiz questions.",
                 "Added practice games, a prompt builder and an in-browser AI tutor using JavaScript, Three.js and Firebase Hosting."],
        "it": ["Built and launched a free online course (JavaScript, Firebase Hosting) with 24 lessons and 72 quiz questions.",
               "Wrote plain-language lessons on protecting private information, spotting AI scams and deepfakes, and checking AI answers."]}),
    "gnnchurn": ("GNN Churn Prediction – Graph Neural Network on Telco Data", "2026", "Personal Project", {
        "data": ["Modelled telecom customers as a graph, with simulated links between them, and trained a GraphSAGE model (PyTorch Geometric) to predict churn, with an XGBoost baseline for comparison.",
                 "Served predictions through a FastAPI backend with a React and D3 dashboard."]}),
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
                 "Configured and managed DNS, DHCP, Active Directory, and a dedicated backup server."]}),
    "jarvis": ("J.A.R.V.I.S. – Voice-First Multi-Modal AI Assistant", "", "Personal Project", {
        "data": ["Architected a modular Python assistant with speech input/output, computer vision, persistent memory, real-time Plotly analytics and an MCP server exposing 35+ tools.",
                 "Engineered a four-provider LLM cascade with per-model cooldowns so it keeps running across service quota limits."],
        "it": ["Built a modular Python assistant (FastAPI, Socket.IO, SQLite) integrating 35+ tools, with ~2.5 s voice round-trips.",
               "Engineered a four-provider fallback cascade with per-model cooldowns so it stays available when external services hit their limits."]}),
}
SIMULATIONS = [
    ("Introduction to Data Science Job Simulation", "Feb 2025", "Commonwealth Bank via Forage",
     ["Built data engineering pipelines to aggregate and extract insights, optimising data-driven decision-making.",
      "Applied data anonymisation techniques to ensure privacy compliance."]),
    ("BCG GenAI Job Simulation", "Mar 2025", "Boston Consulting Group (BCG) via Forage",
     ["Developed an AI-powered financial chatbot using Python and the pandas library.",
      "Interpreted financial data from 10-K/10-Q reports using rule-based logic to deliver user-friendly financial insights."]),
]
CERTIFICATIONS = [  # newest first; an entry may be (text, address) to add a clickable link
    ("Build an MCP Server course  |  Anthropic  |  Dec 2026", "academy.claude.com/verify/57c656e1a62201b9456d8ce9a218f76a"),
    "AI Fluency: Framework and Foundations course  |  Anthropic  |  Dec 2026",
    ("Claude 101 course  |  Anthropic  |  Dec 2026", "academy.claude.com/verify/7497316bb43d59a5fd2fe0d233ba3e05"),
    "Databricks Fundamentals Accreditation  |  Databricks  |  Nov 2026",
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


def link(p, address, size=9.5, bold=False, color="2E74B5"):
    """Add a clickable web address; the visible text leaves out https://."""
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), p.part.relate_to("https://" + address, RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
    r = run(p, address, size=size, bold=bold, color=RGBColor.from_string(color))
    r.font.underline = True
    h.append(r._r)
    p._p.append(h)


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


def entry(doc, title, date, sub, bullets=(), address=None):
    p = para(doc, before=5, after=0)
    p.paragraph_format.tab_stops.add_tab_stop(TEXT_WIDTH, WD_TAB_ALIGNMENT.RIGHT)
    run(p, title, size=10.5, bold=True)
    if date:
        run(p, "\t")
        run(p, date, size=9.5, italic=True, color=GREY)
    s = para(doc, after=1)
    run(s, sub, size=9.5, bold=True, color=BLUE)
    if address:
        run(s, "  |  ", size=9.5, color=GREY)
        link(s, address)
    p.paragraph_format.keep_with_next = True
    s.paragraph_format.keep_with_next = bool(bullets)
    for i, b in enumerate(bullets):
        bp = para(doc, after=0, style="List Bullet")
        bp.paragraph_format.keep_with_next = i < len(bullets) - 1  # don't split an entry over two pages
        run(bp, b, size=10)


def certifications(doc):
    heading(doc, "Certifications")
    for line in CERTIFICATIONS:
        text, address = line if isinstance(line, tuple) else (line, None)
        p = para(doc, after=1)
        run(p, text)
        if address:
            run(p, "  |  ")
            link(p, address, size=9)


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
    c = para(doc, after=2)
    for i, item in enumerate(x for x in [CONTACT[0], phone, *CONTACT[1:]] if x):
        if i:
            run(c, " | ", size=8.5, color=GREY)
        if "/" in item or item.endswith(".io"):
            link(c, item, size=8.5, color="555555")
        else:
            run(c, item, size=8.5, color=GREY)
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

    if t.get("certs_first"):
        certifications(doc)

    heading(doc, "Technical Skills")
    for label, value in t.get("skills", SKILLS):
        p = para(doc, after=1)
        run(p, label + ":  ", bold=True)
        run(p, value)

    heading(doc, "Key Projects")
    for key in t.get("projects", ["fxplanner", "gnnchurn", "aiskills", "capstone", "sysadmin"]):
        title, date, sub, bullets = PROJECTS[key]
        bullets = t.get("bullets", {}).get(key) or bullets.get(variant) or bullets["data"]
        entry(doc, title, date, sub, bullets, LINKS.get(key))

    heading(doc, "Professional Development – Job Simulations (Forage)")
    for title, date, sub, bullets in SIMULATIONS:
        entry(doc, title, date, sub, bullets)

    if not t.get("certs_first"):
        certifications(doc)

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
