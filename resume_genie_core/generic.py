import os
import json
import re
from io import BytesIO
from docx import Document
from docxtpl import DocxTemplate
from PyPDF2 import PdfReader
from openai import AzureOpenAI

# -------------------------------
# Load environment settings
# -------------------------------
def load_local_settings():
    try:
        with open("local.settings.json", "r") as f:
            settings = json.load(f)
            for key, value in settings["Values"].items():
                os.environ[key] = value
    except Exception as e:
        print(f"Failed to load local.settings.json: {e}")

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
        lines = [" ".join(run.text.strip() for run in para.runs if run.text.strip()) for para in doc.paragraphs if para.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = [" ".join(p.text.strip() for p in cell.paragraphs if p.text.strip()) for cell in row.cells]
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
    #matches = re.findall(r'{% for .* in assignments %}(.*?){% endfor %}', template_text, re.DOTALL)
    #matches = re.findall(r'{% for .* in work_experience %}(.*?){% endfor %}', template_text, re.DOTALL)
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

For each field:
- First, try to extract the field using exact name matches or semantic equivalents 
  (e.g., "location" could appear as "address", "current location", etc.).
- If a field is not directly found, return an empty string, list, or dictionary depending on the field type.
- If the field is 'summary' or an equivalent, synthesize a professional summary based on the resume content.
- For scalar fields: if not found, generate a short paragraph or sentence using the resume content.
- For simple list fields: if not found, generate a few relevant list items from the resume's tone and context.
- For grouped dictionary fields: if not found, infer one or more groups with at least 1–2 representative entries.

Always return a valid JSON object where:
- Scalar fields are string values
- Simple list fields are lists of strings
- Grouped dictionary fields are nested dictionaries with string lists

Example format:
{{
  "scalar_field": "...",
  "simple_list_field": ["...", "..."],
  "grouped_dict_field": {{
    "Group": ["item1", "item2"]
  }}
}}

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
def process_resume(resume_bytes, template_bytes, output_path, resume_ext=".docx", template_ext=".docx"):
    resume_text = extract_text_from_bytes(resume_bytes, resume_ext)
    template_doc = Document(BytesIO(template_bytes))
    template_text = "\n".join(p.text for p in template_doc.paragraphs)
    resume_text = re.sub(r'\n{2,}', '\n', resume_text)

    placeholders = DocxTemplate(BytesIO(template_bytes)).get_undeclared_template_variables()

    scalar_like_fields = []
    structured_fields = []

    for field in placeholders:
        field_type = detect_field_type(field, template_text)
        print(f"\nProcessing `{field}`")
        print(f" Detected type: {field_type}")
        #if field_type == "structured_list" and (field == "assignments" or field == "work_experience"):
        if field_type == "structured_list":
            structured_fields.append(field)
        else:
            scalar_like_fields.append((field, field_type))

    context = extract_combined_fields(scalar_like_fields, resume_text)

    for field, field_type in scalar_like_fields:
        if field not in context:
            context[field] = "" if field_type == "scalar" else [] if field_type == "simple_list" else {}

    for field in structured_fields:
        summary_fields = extract_assignment_summary_fields(template_text,field)
        summaries = extract_assignment_summaries(resume_text, summary_fields)
        context[field] = []
        for summary in summaries:
            detail = extract_assignment_details(summary, resume_text)
            if detail:
                context[field].append(detail)

    print("\nFinal context keys:", list(context.keys()))
    missing = [f for f, _ in scalar_like_fields + [(s, 'structured_list') for s in structured_fields] if f not in context]
    if missing:
        print("⚠️ Missing fields:", missing)

    doc = DocxTemplate(BytesIO(template_bytes))
    doc.render(context)
    doc.save(output_path)

# -------------------------------
# Entry Point
# -------------------------------
if __name__ == "__main__":
    resume_path = r"C:\\Resumes\\MohamedAshraff - Copy.docx"
    template_path = r"C:\\Resumes\\generated_jinja_template.docx"
    output_path = r"C:\\Resumes\\output\\MohamedAshraff.docx"

    with open(resume_path, "rb") as file:
        resume_bytes = file.read()
    with open(template_path, "rb") as file:
        template_bytes = file.read()

    process_resume(resume_bytes, template_bytes, output_path)
