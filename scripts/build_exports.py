#!/usr/bin/env python3
"""Generate shareable CV exports from index.html."""

from __future__ import annotations

import base64
import mimetypes
import re
import sys
from pathlib import Path

from bs4 import BeautifulSoup, Comment
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
INDEX = ROOT / "index.html"
EXPORTS = ROOT / "exports"
IMAGE_DIR = ROOT / "cv-images"

BLUE = RGBColor(0x1A, 0x3A, 0x6B)
ACCENT = RGBColor(0x00, 0x70, 0xF3)
MUTED = RGBColor(0x6B, 0x72, 0x80)


def mime_for(path: Path) -> str:
    mime, _ = mimetypes.guess_type(path.name)
    return mime or "application/octet-stream"


def to_data_uri(path: Path) -> str:
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime_for(path)};base64,{encoded}"


def prepare_static_html(soup: BeautifulSoup, *, embed_images: bool) -> BeautifulSoup:
    doc = BeautifulSoup(str(soup), "html.parser")

    for tag in doc.select(".fab, .filter-bar, .modal-overlay, script"):
        tag.decompose()

    for hint in doc.select(".section-hint, .exp-toggle-hint"):
        hint.decompose()

    for card in doc.select(".exp-card"):
        card["class"] = [c for c in card.get("class", []) if c != "hidden"] + ["open"]
        body = card.select_one(".exp-body")
        if body:
            body["class"] = list(set(body.get("class", []) + ["open"]))
            body["style"] = "max-height:none;opacity:1;"

    for img in doc.find_all("img"):
        src = img.get("src", "")
        if not src.startswith("cv-images/"):
            continue
        image_path = ROOT / src
        if embed_images and image_path.is_file():
            img["src"] = to_data_uri(image_path)
        else:
            parent = img.find_parent(class_="project-thumb")
            if parent:
                parent.decompose()
            elif img.get("class") and "header-photo" in img.get("class", []):
                img.decompose()

    for card in doc.select(".project-card"):
        if not card.select_one(".project-thumb"):
            card.select_one(".project-info")

    style = doc.find("style")
    if style:
        style.string = (style.string or "") + """
  .fab, .filter-bar, .modal-overlay, .section-hint, .exp-toggle-hint { display: none !important; }
  .exp-body { max-height: none !important; opacity: 1 !important; }
  header, .section { opacity: 1 !important; animation: none !important; }
  body { background: #fff; }
"""

    return doc


def write_html(path: Path, soup: BeautifulSoup) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("<!DOCTYPE html>\n" + str(soup), encoding="utf-8")


def add_heading(doc: Document, text: str, size: int = 11) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = BLUE
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)


def add_bullets(doc: Document, items: list[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        clean = re.sub(r"<[^>]+>", "", item)
        parts = re.split(r"(\*\*.*?\*\*)", clean)
        for part in parts:
            if part.startswith("**") and part.endswith("**"):
                run = p.add_run(part[2:-2])
                run.bold = True
            else:
                p.add_run(part)


def build_docx(path: Path, *, include_photo: bool) -> None:
    soup = BeautifulSoup(INDEX.read_text(encoding="utf-8"), "html.parser")
    doc = Document()

    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)

    header_table = doc.add_table(rows=1, cols=2 if include_photo else 1)
    header_table.autofit = True
    left = header_table.rows[0].cells[0]

    name = soup.select_one(".header-name h1")
    tagline = soup.select_one(".header-name .tagline")
    if name:
        p = left.paragraphs[0]
        run = p.add_run(name.get_text(strip=True))
        run.bold = True
        run.font.size = Pt(22)
        run.font.color.rgb = BLUE
    if tagline:
        p = left.add_paragraph(tagline.get_text(strip=True))
        p.runs[0].font.color.rgb = MUTED
        p.runs[0].font.size = Pt(10)

    if include_photo:
        photo_path = IMAGE_DIR / "Photo.jpg"
        if photo_path.is_file():
            right = header_table.rows[0].cells[1]
            right.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            right.paragraphs[0].add_run().add_picture(str(photo_path), width=Inches(0.85))

    contacts = []
    for item in soup.select(".header-contact .contact-item"):
        contacts.append(item.get_text(" ", strip=True))
    for link in soup.select(".header-links a"):
        contacts.append(link.get_text(strip=True))
    if contacts:
        p = doc.add_paragraph(" · ".join(contacts))
        p.runs[0].font.size = Pt(9)
        p.runs[0].font.color.rgb = MUTED

    intro = soup.select_one(".intro-text")
    if intro:
        add_heading(doc, "Profile")
        p = doc.add_paragraph()
        for child in intro.children:
            if getattr(child, "name", None) == "strong":
                run = p.add_run(child.get_text())
                run.bold = True
                run.font.color.rgb = BLUE
            elif isinstance(child, str):
                p.add_run(child)

    add_heading(doc, "Professional Experience")
    for card in soup.select(".exp-card"):
        role = card.select_one(".exp-role")
        company = card.select_one(".exp-company")
        meta = card.select_one(".exp-meta")
        if role and company:
            p = doc.add_paragraph()
            r1 = p.add_run(role.get_text(strip=True))
            r1.bold = True
            p.add_run(f" — {company.get_text(strip=True)}")
        if meta:
            p = doc.add_paragraph(meta.get_text(" ", strip=True))
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.color.rgb = MUTED

        desc = card.select_one(".exp-desc")
        if desc:
            doc.add_paragraph(desc.get_text(strip=True))

        inner = card.select_one(".exp-body-inner")
        if inner:
            for block in inner.find_all("div", recursive=False):
                label = block.find("div", recursive=False)
                if label and label.get_text(strip=True):
                    p = doc.add_paragraph()
                    run = p.add_run(label.get_text(strip=True))
                    run.bold = True
                    run.font.size = Pt(9)
                    run.font.color.rgb = ACCENT
                bullets = block.select(".exp-bullets li")
                if bullets:
                    add_bullets(doc, [li.decode_contents() for li in bullets])

            direct_bullets = inner.select(":scope > .exp-bullets li")
            if not direct_bullets:
                direct_bullets = [
                    li for li in inner.select(".exp-bullets li")
                    if li.find_parent("div", recursive=False) is None
                    or li.find_parent("div", recursive=False) == inner
                ]
            if direct_bullets:
                add_bullets(doc, [li.decode_contents() for li in direct_bullets])

        doc.add_paragraph()

    add_heading(doc, "Product Work & Demos")
    for project in soup.select(".project-card"):
        title = project.select_one(".project-name")
        company = project.select_one(".project-company")
        desc = project.select_one(".project-desc")
        link = project.select_one(".project-link")
        if title:
            p = doc.add_paragraph()
            run = p.add_run(title.get_text(strip=True))
            run.bold = True
        if company:
            p = doc.add_paragraph(company.get_text(strip=True))
            p.runs[0].font.color.rgb = MUTED
            p.runs[0].font.size = Pt(9)
        if desc:
            doc.add_paragraph(desc.get_text(strip=True))
        if link and link.get("href") and link["href"] != "#":
            p = doc.add_paragraph(link["href"])
            p.runs[0].font.color.rgb = ACCENT
            p.runs[0].font.size = Pt(9)

    add_heading(doc, "Skills & Expertise")
    for group in soup.select(".skill-group"):
        title = group.select_one(".skill-group-title")
        tags = group.select(".skill-tag")
        if title:
            p = doc.add_paragraph()
            run = p.add_run(title.get_text(strip=True))
            run.bold = True
            run.font.size = Pt(10)
        if tags:
            doc.add_paragraph(", ".join(t.get_text(strip=True) for t in tags))

    add_heading(doc, "Education & Certifications")
    edu_table = doc.add_table(rows=1, cols=2)
    left_col, right_col = edu_table.rows[0].cells

    for item in soup.select(".two-col > div:first-child .edu-item"):
        degree = item.select_one(".edu-degree")
        school = item.select_one(".edu-school")
        date = item.select_one(".edu-date")
        if degree:
            p = left_col.add_paragraph(degree.get_text(strip=True))
            p.runs[0].bold = True
        if school:
            left_col.add_paragraph(school.get_text(strip=True))
        if date:
            p = left_col.add_paragraph(date.get_text(strip=True))
            p.runs[0].font.color.rgb = MUTED
            p.runs[0].font.size = Pt(9)

    for item in soup.select(".two-col > div:last-child .cert-item"):
        name = item.select_one(".cert-name")
        org = item.select_one(".cert-org")
        if name:
            p = right_col.add_paragraph(name.get_text(strip=True))
            p.runs[0].bold = True
        if org:
            p = right_col.add_paragraph(org.get_text(strip=True))
            p.runs[0].font.color.rgb = MUTED
            p.runs[0].font.size = Pt(9)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def main() -> int:
    if not INDEX.is_file():
        print(f"Missing {INDEX}", file=sys.stderr)
        return 1

    soup = BeautifulSoup(INDEX.read_text(encoding="utf-8"), "html.parser")

    with_images = prepare_static_html(soup, embed_images=True)
    without_images = prepare_static_html(soup, embed_images=False)

    write_html(EXPORTS / "Laurent-Nave-CV-with-images.html", with_images)
    write_html(EXPORTS / "Laurent-Nave-CV-no-images.html", without_images)
    build_docx(EXPORTS / "Laurent-Nave-CV.docx", include_photo=True)

    print("Generated:")
    for f in sorted(EXPORTS.glob("Laurent-Nave-CV*")):
        print(f"  {f.relative_to(ROOT)} ({f.stat().st_size // 1024} KB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
