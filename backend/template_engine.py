import datetime
import re
import shutil
import subprocess
import tempfile
import uuid
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as E

from backend.config import find_libreoffice_path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


def q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def para_text(p: E._Element) -> str:
    return "".join(p.xpath(".//w:t/text()", namespaces=NS))


def set_para_text(p: E._Element, text: str) -> None:
    ts = p.xpath(".//w:t", namespaces=NS)
    if not ts:
        r = E.SubElement(p, q("r"))
        ts = [E.SubElement(r, q("t"))]
    ts[0].text = text
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for t in ts[1:]:
        t.text = ""


def is_para_bold(p: E._Element) -> bool:
    for r in p.findall(q("r")):
        t_vals = "".join(r.xpath(".//w:t/text()", namespaces=NS)).strip()
        if not t_vals:
            continue
        rpr = r.find(q("rPr"))
        if rpr is not None and rpr.find(q("b")) is not None:
            b_el = rpr.find(q("b"))
            val = b_el.get(q("val"))
            if val not in ("0", "false"):
                return True
    ppr = p.find(q("pPr"))
    if ppr is not None:
        rpr = ppr.find(q("rPr"))
        if rpr is not None and rpr.find(q("b")) is not None:
            return True
    return False


def set_para_bold(p: E._Element, bold: bool) -> None:
    for r in p.findall(q("r")):
        rpr = r.find(q("rPr"))
        if rpr is None:
            rpr = E.Element(q("rPr"))
            r.insert(0, rpr)
        b_el = rpr.find(q("b"))
        if bold:
            if b_el is None:
                E.SubElement(rpr, q("b"))
            else:
                b_el.attrib.pop(q("val"), None)
        else:
            if b_el is not None:
                rpr.remove(b_el)


def format_long_date(iso_date: str) -> str:
    dt = datetime.date.fromisoformat(str(iso_date)[:10])
    return f"{dt.strftime('%B')} {dt.day}, {dt.year}"


DATE_LINE_RE = re.compile(r"^(?:[A-Z][a-z]+ \d{1,2}, 20\d\d|\{\{issue_date\}\})$")


def find_key_paragraphs(body: E._Element) -> Dict[str, Any]:
    paras = body.findall(q("p"))
    date_idx = None
    salut_idx = None
    intro_idx = None
    lead_idx = None
    after_idx = None
    welcome_idx = None

    for idx, p in enumerate(paras):
        t = para_text(p).strip()
        if date_idx is None and DATE_LINE_RE.match(t):
            date_idx = idx
        if intro_idx is None and t.startswith("UM Tagum College Psychology Program"):
            intro_idx = idx
        if lead_idx is None and t.startswith("In this regard"):
            lead_idx = idx
        if after_idx is None and t.startswith("The abovementioned"):
            after_idx = idx
        if welcome_idx is None and t.startswith("As you welcome"):
            welcome_idx = idx

    if date_idx is not None and intro_idx is not None and date_idx < intro_idx:
        salut_re = re.compile(
            r"^(?:Dear\b|Sir\b|Ma['’]?am\b|Madam\b|\{\{salutation\}\})",
            re.IGNORECASE,
        )
        for idx in range(date_idx + 1, intro_idx):
            t = para_text(paras[idx]).strip()
            if salut_re.match(t):
                salut_idx = idx
                break
        if salut_idx is None:
            # Check for 'Greetings!' or the last non-empty line before intro_idx
            for idx in range(intro_idx - 1, date_idx, -1):
                t = para_text(paras[idx]).strip()
                if t:
                    salut_idx = idx
                    break

    if any(x is None for x in (date_idx, salut_idx, intro_idx, lead_idx, after_idx, welcome_idx)):
        missing = [
            name
            for name, val in (
                ("issue_date", date_idx),
                ("salutation", salut_idx),
                ("intro", intro_idx),
                ("endorsement_lead", lead_idx),
                ("compliance_after", after_idx),
                ("welcome", welcome_idx),
            )
            if val is None
        ]
        raise ValueError(f"Document does not match approved endorsement letter structure; missing: {', '.join(missing)}")

    return {
        "paras": paras,
        "date_idx": date_idx,
        "salut_idx": salut_idx,
        "intro_idx": intro_idx,
        "lead_idx": lead_idx,
        "after_idx": after_idx,
        "welcome_idx": welcome_idx,
    }


def extract_metadata_from_reference_docx(docx_path: Path) -> Dict[str, Any]:
    """
    Inspect an approved Word endorsement letter to extract its recipient block,
    Thru entries, salutation, greeting line, roster column count, duties wording,
    and page geometry.
    """
    with ZipFile(docx_path, "r") as z:
        root = E.fromstring(z.read("word/document.xml"))
    body = root.find(q("body"))
    kp = find_key_paragraphs(body)
    paras = kp["paras"]

    issue_date_text = para_text(paras[kp["date_idx"]]).strip()
    salutation_text = para_text(paras[kp["salut_idx"]]).strip()

    # Check if there is a 'Greetings!' paragraph between salutation and intro
    greeting_line = ""
    for p in paras[kp["salut_idx"] + 1 : kp["intro_idx"]]:
        t = para_text(p).strip()
        if t:
            greeting_line = t
            break

    # Extract recipient & Thru lines between date_idx + 1 and salut_idx
    raw_rec_lines: List[Tuple[str, bool]] = []
    for p in paras[kp["date_idx"] + 1 : kp["salut_idx"]]:
        t = para_text(p).strip()
        b = is_para_bold(p)
        raw_rec_lines.append((t, b))

    # Strip leading and trailing blank lines
    while raw_rec_lines and not raw_rec_lines[0][0]:
        raw_rec_lines.pop(0)
    while raw_rec_lines and not raw_rec_lines[-1][0]:
        raw_rec_lines.pop()

    # Split into primary recipient block and Thru entries
    primary_lines: List[str] = []
    thru_entries: List[Dict[str, Any]] = []
    current_thru: Optional[Dict[str, Any]] = None

    for text_line, is_b in raw_rec_lines:
        if not text_line:
            continue
        is_thru_header = bool(re.match(r"^Thru\s*:", text_line, re.IGNORECASE))
        if is_thru_header or (current_thru is not None and is_b):
            clean_thru_name = re.sub(r"^Thru\s*:\s*", "", text_line, flags=re.IGNORECASE).strip()
            current_thru = {
                "name": clean_thru_name,
                "has_thru_prefix": is_thru_header,
                "title": "",
                "department": "",
                "extra_lines": [],
            }
            thru_entries.append(current_thru)
        elif current_thru is not None:
            if not current_thru["title"]:
                current_thru["title"] = text_line
            elif not current_thru["department"]:
                current_thru["department"] = text_line
            else:
                current_thru["extra_lines"].append(text_line)
        else:
            primary_lines.append(text_line)

    recipient_name = primary_lines[0] if len(primary_lines) >= 1 else ""
    recipient_title = primary_lines[1] if len(primary_lines) >= 2 else ""
    department_or_office = primary_lines[2] if len(primary_lines) >= 3 else ""
    address_lines = primary_lines[3:] if len(primary_lines) >= 4 else []
    institution_name = address_lines[0] if address_lines else department_or_office

    # Inspect roster paragraphs between lead_idx and after_idx
    roster_paras = paras[kp["lead_idx"] + 1 : kp["after_idx"]]
    roster_names = [para_text(p).strip() for p in roster_paras if para_text(p).strip()]
    roster_columns = 1
    for p in roster_paras:
        cols_el = p.xpath(".//w:sectPr/w:cols", namespaces=NS)
        if cols_el:
            num_attr = cols_el[0].get(q("num"))
            if num_attr and int(num_attr) >= 2:
                roster_columns = int(num_attr)

    intro_text = para_text(paras[kp["intro_idx"]]).strip()
    lead_text = para_text(paras[kp["lead_idx"]]).strip()
    compliance_text = para_text(paras[kp["after_idx"]]).strip()
    welcome_text = para_text(paras[kp["welcome_idx"]]).strip()

    # Extract hours from compliance paragraph
    m_hrs = re.search(r"\b(60|100|120|125)\b", compliance_text)
    detected_hours = int(m_hrs.group(1)) if m_hrs else 120

    # Extract page geometry from body sectPr
    sect_pr = body.find(q("sectPr"))
    page_geometry = {"page_size": "A4", "cols": roster_columns}
    if sect_pr is not None:
        pg_sz = sect_pr.find(q("pgSz"))
        pg_mar = sect_pr.find(q("pgMar"))
        if pg_sz is not None:
            page_geometry["width_twips"] = pg_sz.get(q("w"))
            page_geometry["height_twips"] = pg_sz.get(q("h"))
        if pg_mar is not None:
            page_geometry["margins_twips"] = {
                "top": pg_mar.get(q("top")),
                "bottom": pg_mar.get(q("bottom")),
                "left": pg_mar.get(q("left")),
                "right": pg_mar.get(q("right")),
            }

    return {
        "issue_date_sample": issue_date_text,
        "recipient_name": recipient_name,
        "recipient_title": recipient_title,
        "department_or_office": department_or_office,
        "institution_name": institution_name,
        "address_lines": address_lines,
        "thru_entries": thru_entries,
        "salutation": salutation_text,
        "greeting_line": greeting_line,
        "roster_columns": roster_columns,
        "sample_roster_count": len(roster_names),
        "sample_roster_names": roster_names,
        "detected_hours": detected_hours,
        "intro_text": intro_text,
        "lead_text": lead_text,
        "compliance_text": compliance_text,
        "welcome_text": welcome_text,
        "page_geometry": page_geometry,
    }


def create_reusable_template_from_docx(
    reference_docx_path: Path,
    target_template_path: Path,
    setting: str,
    required_hours: int,
) -> Dict[str, Any]:
    """
    Create a scrubbed, reusable .docx template from an approved reference .docx file.
    - Removes all student names from the numbered roster and replaces them with a single
      left-aligned '{{student_name}}' prototype item while preserving column section breaks.
    - Replaces changing dates, recipient block, salutation, hours, and welcome count clause
      with named placeholders.
    - Leaves the original reference file completely untouched.
    """
    meta = extract_metadata_from_reference_docx(reference_docx_path)
    original_student_names = set(meta["sample_roster_names"])

    with ZipFile(reference_docx_path, "r") as z:
        root = E.fromstring(z.read("word/document.xml"))
        body = root.find(q("body"))
        kp = find_key_paragraphs(body)
        paras = kp["paras"]

        # 1. Issue date placeholder
        date_p = paras[kp["date_idx"]]
        set_para_text(date_p, "{{issue_date}}")

        # 2. Recipient + Thru block placeholder prototypes
        # Locate bold and plain paragraph prototypes from existing recipient block
        rec_slice = paras[kp["date_idx"] + 1 : kp["salut_idx"]]
        non_empty_rec = [p for p in rec_slice if para_text(p).strip()]
        bold_proto = deepcopy(non_empty_rec[0]) if non_empty_rec else deepcopy(date_p)
        set_para_bold(bold_proto, True)
        plain_proto = deepcopy(non_empty_rec[1]) if len(non_empty_rec) > 1 else deepcopy(date_p)
        set_para_bold(plain_proto, False)

        # Keep one blank line after date, then {{recipient_block_bold}}, {{recipient_block_plain}}, then one blank line before salutation
        insert_pos = body.index(date_p) + 1
        for p in rec_slice:
            body.remove(p)

        spacer_top = deepcopy(plain_proto)
        set_para_text(spacer_top, "")
        p_bold_ph = deepcopy(bold_proto)
        set_para_text(p_bold_ph, "{{recipient_block_bold}}")
        p_plain_ph = deepcopy(plain_proto)
        set_para_text(p_plain_ph, "{{recipient_block_plain}}")
        spacer_bottom = deepcopy(plain_proto)
        set_para_text(spacer_bottom, "")

        for p_item in (spacer_top, p_bold_ph, p_plain_ph, spacer_bottom):
            body.insert(insert_pos, p_item)
            insert_pos += 1

        # Re-index paragraphs after recipient modification
        kp = find_key_paragraphs(body)
        paras = kp["paras"]

        # 3. Salutation placeholder
        salut_p = paras[kp["salut_idx"]]
        set_para_text(salut_p, "{{salutation}}")

        # 4. Intro paragraph with {{start_date}} and {{end_date}}
        intro_p = paras[kp["intro_idx"]]
        intro_t = para_text(intro_p).replace("Industrial Setting", "Industrial/Organizational Setting")
        intro_t = re.sub(
            r"The (?:training will commence|internship is scheduled).*$",
            "The internship is scheduled from {{start_date}} through {{end_date}}.",
            intro_t,
        )
        set_para_text(intro_p, intro_t)

        # 5. Scrub student roster and replace with a single {{student_name}} prototype
        lead_p = paras[kp["lead_idx"]]
        after_p = paras[kp["after_idx"]]
        old_roster_region = paras[kp["lead_idx"] + 1 : kp["after_idx"]]
        old_name_paras = [p for p in old_roster_region if para_text(p).strip()]
        if not old_name_paras:
            raise ValueError("Reference document has no student roster items to convert into a template.")

        prototype = deepcopy(old_name_paras[0])
        prefix: List[E._Element] = []
        suffix: List[E._Element] = []
        first_name_idx = old_roster_region.index(old_name_paras[0])
        for i_p, p in enumerate(old_roster_region):
            if not para_text(p).strip():
                if i_p < first_name_idx:
                    prefix.append(deepcopy(p))
                else:
                    suffix.append(deepcopy(p))

        sects: List[E._Element] = []
        for p in old_name_paras:
            for s in p.xpath("./w:pPr/w:sectPr", namespaces=NS):
                sects.append(deepcopy(s))
        for s in prototype.xpath("./w:pPr/w:sectPr", namespaces=NS):
            s.getparent().remove(s)

        set_para_text(prototype, "{{student_name}}")
        ppr = prototype.find(q("pPr"))
        if ppr is None:
            ppr = E.SubElement(prototype, q("pPr"))
        jc = ppr.find(q("jc"))
        if jc is None:
            jc = E.SubElement(ppr, q("jc"))
        jc.set(q("val"), "left")
        if sects:
            for s in sects:
                ppr.append(s)

        roster_insert_idx = body.index(lead_p) + 1
        for p in old_roster_region:
            body.remove(p)
        for p in prefix + [prototype] + suffix:
            body.insert(roster_insert_idx, p)
            roster_insert_idx += 1

        # 6. Compliance & hours placeholder ({{required_hours}})
        comp_t = para_text(after_p)
        comp_t = comp_t.replace("STI College College", "STI College")
        comp_t = re.sub(r"\b(60|100|120|125)\s+hours\b", "{{required_hours}} hours", comp_t)
        set_para_text(after_p, comp_t)

        # 7. Welcome paragraph placeholder ({{welcome_count_clause}})
        kp = find_key_paragraphs(body)
        welcome_p = kp["paras"][kp["welcome_idx"]]
        welcome_t = (
            "As you welcome {{welcome_count_clause}}, a dynamic tie-up has just begun paving a wider "
            "opportunity for both of us to work together in this venture. We look forward to a more "
            "fruitful attempt and enriching work experiences for our interns."
        )
        set_para_text(welcome_p, welcome_t)

        xml_bytes = E.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

        target_template_path.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(target_template_path, "w", ZIP_DEFLATED) as dest:
            for info in z.infolist():
                if info.filename == "word/document.xml":
                    dest.writestr(deepcopy(info), xml_bytes)
                else:
                    dest.writestr(deepcopy(info), z.read(info.filename))

    # Verify that no example student names remain in the saved reusable template
    with ZipFile(target_template_path, "r") as check_z:
        check_root = E.fromstring(check_z.read("word/document.xml"))
        all_text = "\n".join(para_text(p) for p in check_root.findall(".//" + q("p")))
        for stu_name in original_student_names:
            if stu_name and stu_name in all_text:
                raise RuntimeError(f"Template scrubbing check failed: stale student name '{stu_name}' found in template.")

    placeholders = [
        "{{issue_date}}",
        "{{recipient_block_bold}}",
        "{{recipient_block_plain}}",
        "{{salutation}}",
        "{{start_date}}",
        "{{end_date}}",
        "{{student_name}}",
        "{{required_hours}}",
        "{{welcome_count_clause}}",
    ]
    return {
        "placeholders": placeholders,
        "metadata": meta,
    }


def build_recipient_lines(profile: Dict[str, Any]) -> List[Tuple[str, bool]]:
    """
    Construct the ordered list of (line_text, is_bold) tuples for the recipient block
    and any optional Thru entries from a recipient or faculty profile.
    Never invents missing details.
    """
    lines: List[Tuple[str, bool]] = []
    rec_name = (profile.get("recipient_name") or profile.get("full_name_with_credentials") or "").strip()
    rec_title = (profile.get("recipient_title") or profile.get("title_line") or "").strip()
    dept = (profile.get("department_or_office") or profile.get("department_line") or "").strip()
    inst = (profile.get("institution_Line") or profile.get("institution_line") or "").strip()
    addr_lines = profile.get("address_lines") or []

    if rec_name:
        lines.append((rec_name, True))
    if rec_title:
        lines.append((rec_title, False))
    if dept:
        lines.append((dept, False))
    if inst and inst not in (dept,):
        lines.append((inst, False))
    for addr in addr_lines:
        addr_s = str(addr).strip()
        if addr_s and addr_s not in (dept, inst):
            lines.append((addr_s, False))

    thru_entries = profile.get("thru_entries") or []
    for idx_t, thru in enumerate(thru_entries):
        t_name = str(thru.get("name") or "").strip()
        if not t_name:
            continue
        lines.append(("", False))
        has_prefix = thru.get("has_thru_prefix")
        if has_prefix is None:
            has_prefix = idx_t == 0 or t_name.lower().startswith("thru:")
        if has_prefix and not t_name.lower().startswith("thru:"):
            thru_header = f"Thru: {t_name}"
        else:
            thru_header = t_name
        lines.append((thru_header, True))
        t_title = str(thru.get("title") or "").strip()
        if t_title:
            lines.append((t_title, False))
        t_dept = str(thru.get("department") or "").strip()
        if t_dept:
            lines.append((t_dept, False))
        for ex in thru.get("extra_lines") or []:
            if str(ex).strip():
                lines.append((str(ex).strip(), False))

    return lines


def generate_docx_from_template(
    template_docx_path: Path,
    output_docx_path: Path,
    profile: Dict[str, Any],
    roster_names: List[str],
    start_date_iso: str,
    end_date_iso: str,
    required_hours: int,
) -> Dict[str, Any]:
    """
    Generate an editable Word (.docx) endorsement letter deterministically from a
    saved reusable template, recipient/faculty profile, and validated student roster.
    """
    if not roster_names:
        raise ValueError("Cannot generate endorsement letter for an empty student roster.")

    issue_date_str = format_long_date(start_date_iso)
    start_date_str = format_long_date(start_date_iso)
    end_date_str = format_long_date(end_date_iso)
    count = len(roster_names)
    welcome_clause = (
        "this psychology student-intern"
        if count == 1
        else f"these {count} psychology student-interns"
    )
    salutation_str = (profile.get("salutation") or "").strip()
    if not salutation_str:
        raise ValueError("Missing salutation in recipient/faculty profile.")

    recipient_lines = build_recipient_lines(profile)
    if not recipient_lines:
        raise ValueError("Missing recipient details in profile.")

    with ZipFile(template_docx_path, "r") as z:
        root = E.fromstring(z.read("word/document.xml"))
        body = root.find(q("body"))
        paras = body.findall(q("p"))

        # 1. Populate issue_date
        for p in paras:
            if para_text(p).strip() == "{{issue_date}}":
                set_para_text(p, issue_date_str)
                break

        # 2. Populate recipient & Thru block using the saved bold/plain prototypes
        bold_ph = next((p for p in paras if para_text(p).strip() == "{{recipient_block_bold}}"), None)
        plain_ph = next((p for p in paras if para_text(p).strip() == "{{recipient_block_plain}}"), None)
        if bold_ph is not None and plain_ph is not None:
            loc = body.index(bold_ph)
            bold_proto = deepcopy(bold_ph)
            plain_proto = deepcopy(plain_ph)
            body.remove(bold_ph)
            body.remove(plain_ph)
            for line_text, is_b in recipient_lines:
                new_p = deepcopy(bold_proto if is_b else plain_proto)
                set_para_text(new_p, line_text)
                set_para_bold(new_p, is_b)
                body.insert(loc, new_p)
                loc += 1

        # 3. Populate salutation
        for p in body.findall(q("p")):
            if para_text(p).strip() == "{{salutation}}":
                set_para_text(p, salutation_str)
                break

        # 4. Populate intro start_date and end_date
        for p in body.findall(q("p")):
            t = para_text(p)
            if "{{start_date}}" in t or "{{end_date}}" in t:
                t = t.replace("{{start_date}}", start_date_str).replace("{{end_date}}", end_date_str)
                set_para_text(p, t)

        # 5. Populate numbered student roster from {{student_name}} prototype
        stu_ph = next((p for p in body.findall(q("p")) if para_text(p).strip() == "{{student_name}}"), None)
        if stu_ph is None:
            raise ValueError("Template is missing '{{student_name}}' roster prototype.")

        sects: List[E._Element] = []
        for s in stu_ph.xpath("./w:pPr/w:sectPr", namespaces=NS):
            sects.append(deepcopy(s))
            s.getparent().remove(s)

        stu_loc = body.index(stu_ph)
        stu_proto = deepcopy(stu_ph)
        body.remove(stu_ph)

        new_stu_paras: List[E._Element] = []
        for name in roster_names:
            np = deepcopy(stu_proto)
            set_para_text(np, name)
            ppr = np.find(q("pPr"))
            if ppr is None:
                ppr = E.SubElement(np, q("pPr"))
            jc = ppr.find(q("jc"))
            if jc is None:
                jc = E.SubElement(ppr, q("jc"))
            jc.set(q("val"), "left")
            new_stu_paras.append(np)

        if sects and new_stu_paras:
            last_ppr = new_stu_paras[-1].find(q("pPr"))
            for s in sects:
                last_ppr.append(s)

        for np in new_stu_paras:
            body.insert(stu_loc, np)
            stu_loc += 1

        # 6. Populate {{required_hours}} and {{welcome_count_clause}}
        for p in body.findall(q("p")):
            t = para_text(p)
            if "{{required_hours}}" in t:
                set_para_text(p, t.replace("{{required_hours}}", str(required_hours)))
            elif "{{welcome_count_clause}}" in t:
                set_para_text(p, t.replace("{{welcome_count_clause}}", welcome_clause))

        xml_bytes = E.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

        output_docx_path.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(output_docx_path, "w", ZIP_DEFLATED) as dest:
            for info in z.infolist():
                if info.filename == "word/document.xml":
                    dest.writestr(deepcopy(info), xml_bytes)
                else:
                    dest.writestr(deepcopy(info), z.read(info.filename))

    return {
        "docx_path": str(output_docx_path),
        "issue_date": issue_date_str,
        "start_date_formatted": start_date_str,
        "end_date_formatted": end_date_str,
        "student_count": count,
        "required_hours": required_hours,
    }


def convert_docx_to_pdf(
    docx_path: Path,
    output_pdf_path: Optional[Path] = None,
    custom_soffice_path: Optional[str] = None,
) -> Optional[Path]:
    """
    Convert a generated .docx file into a PDF using the local LibreOffice renderer
    with an isolated user installation profile.
    """
    lo_path = find_libreoffice_path(custom_soffice_path)
    if not lo_path:
        return None

    target_pdf = output_pdf_path or docx_path.with_suffix(".pdf")
    target_pdf.parent.mkdir(parents=True, exist_ok=True)

    temp_root = Path(tempfile.gettempdir()) / f"iem_lo_{uuid.uuid4().hex[:10]}"
    temp_profile = temp_root / "profile"
    temp_out = temp_root / "out"
    temp_profile.mkdir(parents=True, exist_ok=True)
    temp_out.mkdir(parents=True, exist_ok=True)

    profile_uri = temp_profile.resolve().as_uri()
    try:
        cmd = [
            str(lo_path),
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(temp_out),
            str(docx_path),
        ]
        subprocess.run(
            cmd,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            text=True,
            timeout=60,
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        produced = temp_out / f"{docx_path.stem}.pdf"
        if produced.is_file():
            shutil.copy2(produced, target_pdf)
            return target_pdf
        return None
    finally:
        shutil.rmtree(temp_root, ignore_errors=True)
