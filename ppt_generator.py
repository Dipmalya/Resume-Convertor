from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


def normalize_json_data(json_data):
    """
    Normalize JSON data to match the expected schema format.
    Handles multiple schema variations.
    """
    if not isinstance(json_data, dict):
        return {}
    
    normalized = {}
    
    # Name
    normalized["name"] = json_data.get("name", "")
    
    # Contact info - handle both nested and flat structures
    contact = {}
    if isinstance(json_data.get("contact"), dict):
        contact = json_data["contact"]
    else:
        # Fallback to flat structure
        contact = {
            "email": json_data.get("email", ""),
            "phone": json_data.get("phone", ""),
            "location": json_data.get("location", ""),
            "linkedin": json_data.get("linkedin", ""),
            "github": json_data.get("github", ""),
        }
    normalized["contact"] = contact
    
    # Career summary - try multiple field names
    normalized["career_summary"] = (
        json_data.get("career_summary") or 
        json_data.get("summary") or 
        json_data.get("professional_summary") or
        json_data.get("career_objective", "")
    )
    
    # Experience
    normalized["experience"] = json_data.get("experience", [])
    
    # Education
    normalized["education"] = json_data.get("education", [])
    
    # Skills - handle both nested and flat structures
    skills = json_data.get("skills", {})
    if isinstance(skills, dict):
        normalized["skills"] = skills
    else:
        normalized["skills"] = {"technical_stack": skills if isinstance(skills, list) else []}
    
    # Certifications
    normalized["certifications"] = json_data.get("certifications", [])
    
    # Projects
    normalized["projects"] = json_data.get("projects", [])
    
    return normalized


def _format_contact_details(contact):
    if not isinstance(contact, dict):
        return ""

    items = []
    if contact.get("email"):
        items.append(contact["email"])
    if contact.get("phone"):
        items.append(contact["phone"])
    if contact.get("location"):
        items.append(contact["location"])
    if contact.get("linkedin"):
        items.append(contact["linkedin"])
    if contact.get("github"):
        items.append(contact["github"])

    return " | ".join(items)


def _format_certifications(certifications):
    if not certifications:
        return ""

    lines = []
    for cert in certifications:
        if isinstance(cert, dict):
            name = cert.get("certification_name") or cert.get("name") or ""
            org = cert.get("issuing_organization") or cert.get("organization") or ""
            date = cert.get("date") or cert.get("issue_date") or ""
            parts = [part for part in [name, org, date] if part]
            if parts:
                lines.append(" - ".join(parts))
        else:
            lines.append(str(cert))

    return "\n".join(lines)


def _format_skills(skills):
    if not isinstance(skills, dict):
        return ""

    skills_list = []
    if skills.get("technical_stack"):
        skills_list.extend(skills["technical_stack"] if isinstance(skills["technical_stack"], list) else [skills["technical_stack"]])
    if skills.get("programming_languages"):
        skills_list.extend(skills["programming_languages"] if isinstance(skills["programming_languages"], list) else [skills["programming_languages"]])
    if skills.get("tools_frameworks"):
        skills_list.extend(skills["tools_frameworks"] if isinstance(skills["tools_frameworks"], list) else [skills["tools_frameworks"]])

    return ", ".join(str(skill) for skill in skills_list if skill)


def _format_experience(experience):
    if not experience:
        return ""

    lines = []
    for exp in experience:
        if not isinstance(exp, dict):
            continue

        title = exp.get("job_title") or exp.get("title") or ""
        company = exp.get("company") or exp.get("organization") or ""
        header = ""
        if title and company:
            header = f"{title} at {company}"
        elif title:
            header = title
        elif company:
            header = company

        if header:
            lines.append(header)

        duration_parts = []
        duration = exp.get("duration")
        if isinstance(duration, dict):
            start = duration.get("start_date") or duration.get("from") or ""
            end = duration.get("end_date") or duration.get("to") or ""
            if start and end:
                duration_parts.append(f"{start} - {end}")
            elif start:
                duration_parts.append(start)
            elif end:
                duration_parts.append(end)
        elif duration:
            duration_parts.append(str(duration))

        if exp.get("location"):
            duration_parts.append(exp["location"])
        if duration_parts:
            lines.append(" | ".join(duration_parts))

        description = exp.get("description") or exp.get("details") or exp.get("summary") or ""
        if description:
            lines.append(description)

        lines.append("")

    return "\n".join(lines).strip()


def _replace_text_in_frame(text_frame, mapping):
    for paragraph in text_frame.paragraphs:
        full_text = "".join(run.text for run in paragraph.runs)
        replaced = full_text
        for key, value in mapping.items():
            if key in replaced:
                replaced = replaced.replace(key, value)
        if replaced != full_text:
            if paragraph.runs:
                paragraph.runs[0].text = replaced
                for run in paragraph.runs[1:]:
                    run.text = ""
            else:
                paragraph.text = replaced


def _replace_placeholders_in_shape(shape, mapping, slide):
    # Handle text frames (including placeholders)
    if hasattr(shape, "text_frame") and shape.has_text_frame:
        # Check each paragraph for placeholder keys
        for paragraph in list(shape.text_frame.paragraphs):
            full_text = "".join(run.text for run in paragraph.runs)
            replaced_any = False
            for key, value in mapping.items():
                if key in full_text:
                    replaced_any = True
                    # SPECIAL CASE: Skills -> render bulleted list, columns if >4
                    if key == "User_Skill":
                        # build skills list from value
                        skills_list = []
                        if isinstance(value, dict):
                            if value.get("technical_stack"):
                                skills_list.extend(value["technical_stack"] if isinstance(value["technical_stack"], list) else [value["technical_stack"]])
                            if value.get("programming_languages"):
                                skills_list.extend(value["programming_languages"] if isinstance(value["programming_languages"], list) else [value["programming_languages"]])
                            if value.get("tools_frameworks"):
                                skills_list.extend(value["tools_frameworks"] if isinstance(value["tools_frameworks"], list) else [value["tools_frameworks"]])
                        elif isinstance(value, list):
                            skills_list = value
                        else:
                            skills_list = [s.strip() for s in str(value).split(",") if s.strip()]

                        # clear original paragraph
                        paragraph.runs[0].text = ""
                        for run in paragraph.runs[1:]:
                            run.text = ""

                        if not skills_list:
                            continue

                        if len(skills_list) <= 4:
                            # put all in the same shape as bulleted lines
                            first = True
                            for skill in skills_list:
                                if first:
                                    paragraph.runs[0].text = f"• {skill}"
                                    first = False
                                else:
                                    p = shape.text_frame.add_paragraph()
                                    p.text = f"• {skill}"
                                    p.font.size = Pt(14)
                        else:
                            # create two side-by-side textboxes based on the original shape bbox
                            left = shape.left
                            top = shape.top
                            half_width = int(shape.width / 2)
                            height = shape.height

                            # split skills into two roughly equal columns
                            mid = (len(skills_list) + 1) // 2
                            left_skills = skills_list[:mid]
                            right_skills = skills_list[mid:]

                            # remove placeholder text from original shape
                            paragraph.runs[0].text = ""
                            for run in paragraph.runs[1:]:
                                run.text = ""

                            # add left textbox
                            left_tb = slide.shapes.add_textbox(left, top, half_width - Pt(6), height)
                            lt_frame = left_tb.text_frame
                            lt_frame.word_wrap = True
                            first = True
                            for sk in left_skills:
                                if first:
                                    lt_frame.paragraphs[0].text = f"• {sk}"
                                    lt_frame.paragraphs[0].font.size = Pt(14)
                                    first = False
                                else:
                                    p = lt_frame.add_paragraph()
                                    p.text = f"• {sk}"
                                    p.font.size = Pt(14)

                            # add right textbox
                            right_tb = slide.shapes.add_textbox(left + half_width + Pt(6), top, half_width - Pt(6), height)
                            rt_frame = right_tb.text_frame
                            rt_frame.word_wrap = True
                            first = True
                            for sk in right_skills:
                                if first:
                                    rt_frame.paragraphs[0].text = f"• {sk}"
                                    rt_frame.paragraphs[0].font.size = Pt(14)
                                    first = False
                                else:
                                    p = rt_frame.add_paragraph()
                                    p.text = f"• {sk}"
                                    p.font.size = Pt(14)

                    # SPECIAL CASE: Experience -> formatted entries with bold title/company
                    elif key in ("User_Experience", "user_Expereince"):
                        exps = value if isinstance(value, list) else []

                        # clear original paragraph
                        paragraph.runs[0].text = ""
                        for run in paragraph.runs[1:]:
                            run.text = ""

                        first_para = True
                        for exp in exps:
                            if not isinstance(exp, dict):
                                continue
                            title = exp.get("job_title") or exp.get("title") or ""
                            company = exp.get("company") or exp.get("organization") or ""
                            header = ""
                            if title and company:
                                header = f"{title} at {company}"
                            elif title:
                                header = title
                            elif company:
                                header = company

                            if header:
                                if first_para:
                                    p = paragraph
                                    first_para = False
                                else:
                                    p = shape.text_frame.add_paragraph()
                                p.text = header
                                p.font.bold = True
                                p.font.size = Pt(11)

                            duration_parts = []
                            duration = exp.get("duration")
                            if isinstance(duration, dict):
                                start = duration.get("start_date") or duration.get("from") or ""
                                end = duration.get("end_date") or duration.get("to") or ""
                                if start and end:
                                    duration_parts.append(f"{start} - {end}")
                                elif start:
                                    duration_parts.append(start)
                                elif end:
                                    duration_parts.append(end)
                            elif duration:
                                duration_parts.append(str(duration))

                            if exp.get("location"):
                                duration_parts.append(exp["location"])

                            if duration_parts:
                                p = shape.text_frame.add_paragraph()
                                p.text = " | ".join(duration_parts)
                                p.font.bold = False
                                p.font.size = Pt(9)

                            description = exp.get("description") or exp.get("details") or exp.get("summary") or ""
                            if description:
                                p = shape.text_frame.add_paragraph()
                                p.text = description
                                p.font.size = Pt(14)

                            # spacer
                            shape.text_frame.add_paragraph()

                    else:
                        # default replacement for simple placeholders
                        new_text = str(value)
                        if full_text == key:
                            paragraph.runs[0].text = new_text
                            for run in paragraph.runs[1:]:
                                run.text = ""
                        else:
                            paragraph.runs[0].text = full_text.replace(key, new_text)
                            for run in paragraph.runs[1:]:
                                run.text = ""

            # end for mapping
            # if replaced_any: continue to next paragraph
    # Handle tables
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                _replace_text_in_frame(cell.text_frame, mapping)
    # Recurse into grouped shapes
    if hasattr(shape, "shapes"):
        for child in shape.shapes:
            _replace_placeholders_in_shape(child, mapping, slide)


def create_resume_ppt(json_data, template_file="resume.pptx", output_file="resume_updated.pptx"):
    """
    Create a PowerPoint presentation with a single slide containing resume details in resume format.
    
    Args:
        json_data (dict): The resume data in JSON format
        output_file (str): Output file path for the PowerPoint presentation
    """
    # Normalize the data to handle different schema formats
    json_data = normalize_json_data(json_data)
    
    if not any(json_data.values()):
        print("Warning: No valid resume data found. Loading template and keeping placeholders.")

    placeholder_mapping = {
        "User_Name": json_data.get("name", ""),
        "User_Contact": _format_contact_details(json_data.get("contact", {})),
        "User_Training": _format_certifications(json_data.get("certifications", [])),
        "User_Background": json_data.get("career_summary", ""),
        "User_Skill": json_data.get("skills", {}),
        "User_Experience": json_data.get("experience", []),
        "user_Expereince": json_data.get("experience", []),
    }

    try:
        prs = Presentation(template_file)
        print(f"Loaded template: {template_file}")
    except FileNotFoundError:
        print(f"Template not found: {template_file}. Creating a blank presentation instead.")
        prs = Presentation()
        prs.slide_width = Inches(14)
        prs.slide_height = Inches(7.5)
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(255, 255, 255)

    for slide in prs.slides:
        for shape in slide.shapes:
            _replace_placeholders_in_shape(shape, placeholder_mapping, slide)

    prs.save(output_file)
    print(f"PowerPoint presentation created: {output_file}")
    return output_file
