import os
import json
import re
from io import BytesIO
from docx import Document
from docxtpl import DocxTemplate
from PyPDF2 import PdfReader
from openai import AzureOpenAI

def load_local_settings():
    try:
        with open("local.settings.json", "r") as f:
            settings = json.load(f)
            for key, value in settings["Values"].items():
                os.environ[key] = value
    except:
        pass

load_local_settings()

# -------------------------------
# Azure OpenAI Client
# -------------------------------
client = AzureOpenAI(
    api_key=os.getenv("AZURE_OPENAI_API_KEY"),
    api_version=os.getenv("AZURE_OPENAI_API_VERSION"),
    azure_endpoint=os.getenv("AZURE_OPENAI_ENDPOINT")
)
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")

# -------------------------------
# Resume/Template Helpers
# -------------------------------
def extract_text_from_bytes(data: bytes, extension: str):
    extension = extension.lower()
    if extension == ".docx":
        doc = Document(BytesIO(data))
        lines = [" ".join(run.text.strip() for run in para.runs if run.text.strip()) 
                 for para in doc.paragraphs if para.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = [" ".join(p.text.strip() for p in cell.paragraphs if p.text.strip()) 
                            for cell in row.cells]
                if any(row_text):
                    lines.append(" | ".join(row_text))
        return "\n".join(lines)
    elif extension == ".pdf":
        return "\n".join(page.extract_text() or "" for page in PdfReader(BytesIO(data)).pages)
    raise ValueError("Unsupported file format")

def clean_json_text(text):
    if text.startswith("```json") or text.startswith("```"):
        return "\n".join(text.split("\n")[1:-1]).strip()
    return text.strip()

# -------------------------------
# GPT Call
# -------------------------------
def call_gpt(prompt):
    try:
        response = client.chat.completions.create(
            model=AZURE_OPENAI_DEPLOYMENT,
            messages=[
                {"role": "system", "content": "You are a helpful resume parser."},
                {"role": "user", "content": prompt}
            ],
            temperature=0
        )
        return clean_json_text(response.choices[0].message.content.strip())
    except Exception as e:
        print(f"GPT call failed: {e}")
        return ""

# -------------------------------
# Field Type Detection
# -------------------------------
def detect_format_from_comments(field, template_text):
    lines = template_text.splitlines()
    for i, line in enumerate(lines):
        if field in line:
            for j in range(max(i - 2, 0), i + 1):
                match = re.search(r'{#\s*format:\s*(\w+)\s*#}', lines[j])
                if match:
                    return match.group(1).lower()
    return None

def detect_type_from_jinja(field, template_text):
    grouped = re.search(r'{%\s*for\s+[^,]+,\s*[^,]+\s+in\s+' + re.escape(field) + r'\s*%}', template_text)
    simple = re.search(r'{%\s*for\s+[^\s]+\s+in\s+' + re.escape(field) + r'\s*%}', template_text)
    if grouped:
        return "grouped_dict"
    elif simple:
        return "simple_list"
    return "scalar"

def detect_field_type(field, template_text, logger=None):
    hint = detect_format_from_comments(field, template_text)
    if hint:
        return "simple_list" if hint == "bulleted_list" else hint
    return detect_type_from_jinja(field, template_text)

# -------------------------------
# Assignment Field Detection
# -------------------------------
def extract_assignment_summary_fields(template_text, field_name):
    summary_fields = []
    pattern = rf'{{% for .* in {re.escape(field_name)} %}}(.*?){{% endfor %}}'
    matches = re.findall(pattern, template_text, re.DOTALL)
    if matches:
        body = matches[0]
        summary_fields = re.findall(r'{{\s*[^.]*\.(\w+)\s*}}', body)
    return list(set(summary_fields))

# -------------------------------
# Combined Field Extraction
# -------------------------------
def extract_combined_fields(field_type_pairs, resume_text, logger=None):
    field_map = {}
    for f, t in field_type_pairs:
        field_map.setdefault(t, []).append(f)

    sections = []
    for t, fields in field_map.items():
        field_list = "\n".join(f"- {f}" for f in fields)
        if t == "scalar":
            sections.append(f"Scalar fields:\n{field_list}")
        elif t == "simple_list":
            sections.append(f"Simple list fields:\n{field_list}")
        elif t == "grouped_dict":
            sections.append(f"Grouped dictionary fields:\n{field_list}")

    prompt = f"""
You are a resume parser.

Extract the following fields from the resume and return a JSON object. Use the exact field names as listed below.

--- Fields to Extract ---
{chr(10).join(sections)}

--- Resume Content ---
{resume_text}
"""
    try:
        result = json.loads(call_gpt(prompt))
        return result
    except Exception as e:
        print(f"Failed to extract combined fields: {e}")
        return {}

# -------------------------------
# Assignments: Summary & Detail
# -------------------------------
def extract_assignment_summaries(resume_text, summary_fields, logger=None):
    bullet_fields = "\n".join(f"- {f}" for f in summary_fields)
    field_json = ",\n".join(f'      "{f}": "..."' for f in summary_fields)

    prompt = f"""
You are a resume parser.

Extract a list of job assignments **summaries** from the resume. For each assignment, include:

{bullet_fields}

Return JSON:
{{
  "summaries": [
    {{
{field_json}
    }}
  ]
}}

Resume:
{resume_text}
"""
    try:
        result = json.loads(call_gpt(prompt))
        return result.get("summaries", [])
    except Exception as e:
        print(f"Failed to extract summaries  {e}")
        return []

def extract_assignment_details(summary, resume_text, logger=None):
    prompt = f"""
You are a resume parser.

Based on the following summary:
{json.dumps(summary, indent=2)}

Extract the full assignment details from the resume including:
- {"\n- ".join(summary.keys())}
- responsibilities (as a bullet list)
- environment

Return JSON:
{{
  "assignment": {{
    {",\n    ".join(f'"{k}": "..."' for k in summary.keys())},
    "responsibilities": ["...", "..."],
    "environment": "..."
  }}
}}

Resume:
{resume_text}
"""
    try:
        result = json.loads(call_gpt(prompt))
        return result.get("assignment")
    except Exception as e:
        print(f"Failed to extract assignment detail  {e}")
        return None

# -------------------------------
# Main Processor
# -------------------------------
def process_resume(resume_bytes, template_bytes, output_path, resume_ext, template_ext=".docx"):
    resume_text = extract_text_from_bytes(resume_bytes, resume_ext)
    template_doc = Document(BytesIO(template_bytes))
    template_text = "\n".join(p.text for p in template_doc.paragraphs)
    resume_text = re.sub(r'\n{2,}', '\n', resume_text)

    placeholders = DocxTemplate(BytesIO(template_bytes)).get_undeclared_template_variables()

    scalar_like_fields = []
    structured_fields = []

    for field in placeholders:
        field_type = detect_field_type(field, template_text)
        if field_type == "structured_list":
            structured_fields.append(field)
        else:
            scalar_like_fields.append((field, field_type))

    context = extract_combined_fields(scalar_like_fields, resume_text)

    for field, field_type in scalar_like_fields:
        if field not in context:
            context[field] = "" if field_type == "scalar" else [] if field_type == "simple_list" else {}

    for field in structured_fields:
        summary_fields = extract_assignment_summary_fields(template_text, field)
        summaries = extract_assignment_summaries(resume_text, summary_fields)
        context[field] = []
        for summary in summaries:
            detail = extract_assignment_details(summary, resume_text)
            if detail:
                context[field].append(detail)

    doc = DocxTemplate(BytesIO(template_bytes))
    doc.render(context)
    temp_buffer = BytesIO()
    doc.save(temp_buffer)
    temp_buffer.seek(0)
    
    doc = Document(temp_buffer)
    clean_extra_blank_paragraphs(doc, 2)
    doc.save(output_path)

def clean_extra_blank_paragraphs(doc, max_allowed_blank_lines=2):
    blank_count = 0
    paragraphs_to_remove = []
    for para in doc.paragraphs:
        if not para.text.strip():
            blank_count += 1
            if blank_count > max_allowed_blank_lines:
                paragraphs_to_remove.append(para)
        else:
            blank_count = 0
    for para in paragraphs_to_remove:
        if para._element.getparent() is not None:
            para._element.getparent().remove(para._element)


if __name__ == "__main__":
    #if resume generator from template
    resume_path = r"C:\\Resumes\\Sahayarani Jesudass_Resume.docx"
    template_path = r"C:\\Resumes\\AgreeYa_template_jinja.docx"
    output_path = r"C:\\Resumes\\output\\Sahayarani Jesudass.docx"

    with open(resume_path, "rb") as file:
        resume_bytes = file.read()
    with open(template_path, "rb") as file:
        template_bytes = file.read()
    extension = os.path.splitext(resume_path)[1]  # Includes the dot, e.g. '.pdf'

    process_resume(resume_bytes, template_bytes, output_path, extension)