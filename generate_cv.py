from __future__ import annotations

import copy
import os
import shutil
import subprocess
import sys
from pathlib import Path

import yaml
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

BASE = Path(__file__).resolve().parent


def load_yaml(path: Path):
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def norm(text: str) -> str:
    return " ".join((text or "").strip().split()).casefold()


def find_paragraph(doc: Document, text: str):
    target = norm(text)
    for p in doc.paragraphs:
        if norm(p.text) == target:
            return p
    raise ValueError(f'Could not find section heading: "{text}"')


def body_paragraphs_between(doc: Document, start_heading: str, end_heading: str):
    paragraphs = doc.paragraphs
    start_target = norm(start_heading)
    end_target = norm(end_heading)
    s = next((i for i, p in enumerate(paragraphs) if norm(p.text) == start_target), None)
    e = next((i for i, p in enumerate(paragraphs) if norm(p.text) == end_target), None)
    if s is None:
        raise ValueError(f'Could not find section heading: "{start_heading}"')
    if e is None:
        raise ValueError(f'Could not find section heading: "{end_heading}"')
    if e <= s:
        raise ValueError(f'Section order error: "{end_heading}" appears before "{start_heading}"')
    return paragraphs[s], paragraphs[e], paragraphs[s + 1:e]


def remove_paragraph(paragraph):
    p = paragraph._element
    p.getparent().remove(p)
    paragraph._p = paragraph._element = None


def clone_ppr(template_p):
    if template_p is None or template_p._p.pPr is None:
        return None
    return copy.deepcopy(template_p._p.pPr)


def clone_rpr(template_p):
    if template_p is None or not template_p.runs:
        return None
    rpr = template_p.runs[0]._r.rPr
    return copy.deepcopy(rpr) if rpr is not None else None


def new_paragraph_before(anchor_p, text="", template_p=None, bullet=False):
    new_p = OxmlElement("w:p")
    ppr = clone_ppr(template_p)
    if ppr is not None:
        new_p.append(ppr)

    if bullet and template_p is None:
        pPr = new_p.get_or_add_pPr()
        numPr = OxmlElement("w:numPr")
        ilvl = OxmlElement("w:ilvl")
        ilvl.set(qn("w:val"), "0")
        numId = OxmlElement("w:numId")
        numId.set(qn("w:val"), "1")
        numPr.append(ilvl)
        numPr.append(numId)
        pPr.append(numPr)

    r = OxmlElement("w:r")
    rpr = clone_rpr(template_p)
    if rpr is not None:
        r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    new_p.append(r)
    anchor_p._p.addprevious(new_p)
    return new_p


def clone_hyperlink_rpr(template_p):
    if template_p is None:
        return None
    rpr = template_p._p.find('.//' + qn("w:hyperlink") + '/' + qn("w:r") + '/' + qn("w:rPr"))
    return copy.deepcopy(rpr) if rpr is not None else None


def add_hyperlink(paragraph_element, text: str, url: str, template_p=None):
    """Append an external hyperlink while matching the CV's existing link styling."""
    if not text:
        return
    if not url:
        # No URL available: still keep the same visible link styling.
        r = OxmlElement("w:r")
        rpr = clone_hyperlink_rpr(template_p)
        if rpr is not None:
            r.append(rpr)
        t = OxmlElement("w:t")
        t.text = text
        r.append(t)
        paragraph_element.append(r)
        return

    part = template_p.part if template_p is not None else None
    if part is None:
        raise ValueError("A template paragraph is required to create a hyperlink relationship.")
    rid = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rid)

    r = OxmlElement("w:r")
    rpr = clone_hyperlink_rpr(template_p)
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "36778E")
        underline = OxmlElement("w:u")
        underline.set(qn("w:val"), "single")
        underline.set(qn("w:color"), "36778E")
        rpr.extend([color, underline])
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    hyperlink.append(r)
    paragraph_element.append(hyperlink)


def _clone_role_rpr(template_p, want_bold: bool):
    if template_p is not None:
        for run in template_p.runs:
            if bool(run.bold) == want_bold:
                rpr = run._r.rPr
                if rpr is not None:
                    return copy.deepcopy(rpr)
    return None


def _ensure_bold(rpr, bold: bool):
    if rpr is None:
        rpr = OxmlElement("w:rPr")
    for tag in ("w:b", "w:bCs"):
        for el in list(rpr.findall(qn(tag))):
            rpr.remove(el)
    if bold:
        b = OxmlElement("w:b")
        b.set(qn("w:val"), "1")
        rpr.append(b)
    return rpr


def append_text_run(paragraph_element, text: str, template_p=None, bold=False):
    r = OxmlElement("w:r")
    rpr = _clone_role_rpr(template_p, bold)
    if rpr is None:
        rpr = clone_rpr(template_p)
    rpr = _ensure_bold(rpr, bold)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    paragraph_element.append(r)


def set_single_run_bold(paragraph_element, prefix: str, rest: str, template_p=None):
    # Clear generated text runs/hyperlinks while keeping paragraph properties.
    for child in list(paragraph_element):
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            paragraph_element.remove(child)
    if prefix:
        append_text_run(paragraph_element, prefix, template_p=template_p, bold=True)
    if rest:
        append_text_run(paragraph_element, rest, template_p=template_p, bold=False)


def project_layout(existing, title: str, repo_display: str):
    """Reuse each existing project's own title/link paragraph layout when possible."""
    title_n, repo_n = norm(title), norm(repo_display)
    for i, p in enumerate(existing):
        text_n = norm(p.text)
        if title_n and text_n == title_n:
            repo_p = None
            if repo_n:
                for q in existing[i + 1:i + 3]:
                    if norm(q.text) == repo_n:
                        repo_p = q
                        break
            return {"combined": False, "title": p, "repo": repo_p}
        if title_n and repo_n and text_n == norm(f"{title} {repo_display}"):
            return {"combined": True, "title": p, "repo": p}
    return None


def build_combined_project_line(anchor, title, repo_display, repo_url, template_p):
    p = new_paragraph_before(anchor, "", template_p=template_p)
    # new_paragraph_before inserted an empty run; replace it with title + hyperlink.
    for child in list(p):
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            p.remove(child)
    append_text_run(p, title + " ", template_p=template_p, bold=True)
    add_hyperlink(p, repo_display, repo_url, template_p=template_p)
    return p

def choose_templates(existing, kind: str):
    nonempty = [p for p in existing if p.text.strip()]
    if kind == "projects":
        title = nonempty[0] if len(nonempty) >= 1 else None
        repo = nonempty[1] if len(nonempty) >= 2 else title
        bullet = next((p for p in nonempty if p.text.strip().startswith("•")), None)
        if bullet is None:
            # Word bullets often don't include the bullet symbol in p.text.
            bullet = nonempty[2] if len(nonempty) >= 3 else title
        return {"title": title, "repo": repo, "bullet": bullet}
    return {"line": nonempty[0] if nonempty else None}


def replace_simple_list(doc, start_h, end_h, items):
    _, end, existing = body_paragraphs_between(doc, start_h, end_h)
    tpl = choose_templates(existing, "simple")["line"]
    for item in items:
        new_paragraph_before(end, str(item), template_p=tpl, bullet=True)
    for p in existing:
        remove_paragraph(p)


def replace_projects(doc, start_h, end_h, projects, max_items=6):
    _, end, existing = body_paragraphs_between(doc, start_h, end_h)
    tpls = choose_templates(existing, "projects")

    selected = [p for p in projects if p.get("enabled", True)][:max_items]
    for project in selected:
        title = str(project.get("title", "Untitled Project"))
        repo = str(project.get("repo", "")).strip()
        repo_display = str(project.get("repo_display", repo)).strip()
        bullets = [str(x) for x in project.get("bullets", []) if str(x).strip()]
        layout = project_layout(existing, title, repo_display)

        if layout and layout["combined"] and repo_display:
            build_combined_project_line(end, title, repo_display, repo, layout["title"])
        else:
            title_tpl = layout["title"] if layout else tpls["title"]
            repo_tpl = (layout["repo"] if layout and layout["repo"] is not None else tpls["repo"])
            new_paragraph_before(end, title, template_p=title_tpl)
            if repo_display:
                repo_p = new_paragraph_before(end, "", template_p=repo_tpl)
                # Remove placeholder empty run and append the real hyperlink.
                for child in list(repo_p):
                    if child.tag in (qn("w:r"), qn("w:hyperlink")):
                        repo_p.remove(child)
                add_hyperlink(repo_p, repo_display, repo, template_p=repo_tpl)

        for bullet in bullets:
            new_paragraph_before(end, bullet, template_p=tpls["bullet"], bullet=True)
    for p in existing:
        remove_paragraph(p)


def replace_skills(doc, start_h, end_h, skills):
    _, end, existing = body_paragraphs_between(doc, start_h, end_h)
    nonempty = [p for p in existing if p.text.strip()]
    fallback = nonempty[0] if nonempty else None

    for idx, entry in enumerate(skills):
        category = str(entry.get("category", "")).strip()
        items = str(entry.get("items", "")).strip()
        # Reuse the corresponding original skills paragraph where available.
        tpl = nonempty[idx] if idx < len(nonempty) else fallback
        p = new_paragraph_before(end, "", template_p=tpl)
        if category:
            set_single_run_bold(p, f"{category}: ", items, template_p=tpl)
        else:
            set_single_run_bold(p, "", items, template_p=tpl)
    for p in existing:
        remove_paragraph(p)


def convert_to_pdf(docx_path: Path, pdf_path: Path, command: str):
    executable = shutil.which(command)
    if not executable:
        print(f"[warning] {command!r} not found; DOCX created, PDF skipped.")
        return False

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    temp_dir = pdf_path.parent / ".pdf_tmp"
    temp_dir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run(
            [executable, "--headless", "--convert-to", "pdf", "--outdir", str(temp_dir), str(docx_path)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        produced = temp_dir / f"{docx_path.stem}.pdf"
        if not produced.exists():
            print("[warning] LibreOffice ran but no PDF was produced.")
            return False
        shutil.move(str(produced), str(pdf_path))
        return True
    except subprocess.CalledProcessError as e:
        print("[warning] PDF conversion failed; DOCX is still available.")
        if e.stderr:
            print(e.stderr.strip())
        return False
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def main():
    cfg = load_yaml(BASE / "config.yaml")
    master = BASE / cfg.get("master_cv", "master_cv.docx")
    out_docx = BASE / cfg.get("output_docx", "output/JAMILL-NAIPAO-CV.docx")
    out_pdf = BASE / cfg.get("output_pdf", "output/JAMILL-NAIPAO-CV.pdf")

    if not master.exists():
        print("ERROR: master_cv.docx was not found.")
        print(f"Put your original Word CV here: {master}")
        print("The PDF is useful for reference, but the automation intentionally edits the Word master to preserve layout.")
        sys.exit(2)

    data_projects = load_yaml(BASE / "data/projects.yaml").get("projects", [])
    data_pip = load_yaml(BASE / "data/projects_in_progress.yaml").get("items", [])
    data_certs = load_yaml(BASE / "data/certifications.yaml").get("certifications", [])
    data_pd = load_yaml(BASE / "data/professional_development.yaml").get("items", [])
    data_skills = load_yaml(BASE / "data/technical_skills.yaml").get("skills", [])

    doc = Document(master)
    sections = cfg.get("sections", {})

    sec = sections.get("projects", {})
    if sec.get("enabled", True):
        replace_projects(doc, sec["heading"], sec["next_heading"], data_projects, int(sec.get("max_items", 6)))

    sec = sections.get("projects_in_progress", {})
    if sec.get("enabled", True):
        replace_simple_list(doc, sec["heading"], sec["next_heading"], data_pip)

    sec = sections.get("certifications", {})
    if sec.get("enabled", True):
        replace_simple_list(doc, sec["heading"], sec["next_heading"], data_certs)

    sec = sections.get("professional_development", {})
    if sec.get("enabled", True):
        replace_simple_list(doc, sec["heading"], sec["next_heading"], data_pd)

    sec = sections.get("technical_skills", {})
    if sec.get("enabled", True):
        replace_skills(doc, sec["heading"], sec["next_heading"], data_skills)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    print(f"Created: {out_docx}")

    pdf_cfg = cfg.get("pdf", {})
    if pdf_cfg.get("generate", True):
        if convert_to_pdf(out_docx, out_pdf, pdf_cfg.get("libreoffice_command", "libreoffice")):
            print(f"Created: {out_pdf}")


if __name__ == "__main__":
    main()
