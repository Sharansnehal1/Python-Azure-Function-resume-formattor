import os
import json
import re
from io import BytesIO
from docx import Document
from docxtpl import DocxTemplate
from PyPDF2 import PdfReader
from openai import AzureOpenAI
import base64
import logging
import io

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

def call_gpt_jinja(prompt):
    response = client.chat.completions.create(
        model=AZURE_OPENAI_DEPLOYMENT,
        messages=[{"role": "user", "content": prompt}],
        temperature=0
    )
    message = response.choices[0].message.content
    code_match = re.search(r"```python(.*?)```", message, re.DOTALL)
    return code_match.group(1).strip() if code_match else message.strip()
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
        print("Missing fields:", missing)


    doc = DocxTemplate(BytesIO(template_bytes))    
    doc.render(context)
       # Save to a temporary BytesIO buffer
    temp_buffer = BytesIO()
    doc.save(temp_buffer)
    temp_buffer.seek(0)
    
    # Load as regular Document for cleaning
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
    
    # Remove paragraphs safely
    for para in paragraphs_to_remove:
        if para._element.getparent() is not None:
            para._element.getparent().remove(para._element)




# ====== STYLE UTIL ======
def extract_paragraph_style(para):
    if para.runs:
        run = para.runs[0]
        return {
            "font": run.font.name,
            "size": run.font.size,
            "bold": run.bold,
            "italic": run.italic,
            "underline": run.underline,
        }
    return None

# ====== STEP 1: Extract Sections from base64-encoded .docx ======
def extract_sections_from_docx_bytes(doc):
    sections = {}
    current_section = None
    current_paras = []

    for para in doc.paragraphs:
        text = para.text.strip()

        if text.lower().startswith("[section:") and text.endswith("]"):
            current_section = text[9:-1].strip().lower().replace(" ", "_")
            current_paras = []

        elif text == "[End]" and current_section:
            text_block = "\n".join([p.text for p in current_paras]).strip()
            example_style = extract_paragraph_style(current_paras[0]) if current_paras else None
            sections[current_section] = {
                "text": text_block,
                "style": example_style
            }
            current_section = None

        elif current_section:
            current_paras.append(para)

    return sections

# ====== STEP 2: Build Prompt ======
def build_prompt(sections):
    prompt = '''
You are converting a resume into a Jinja2 template.

Each section is wrapped like:
[Section:section_name]
original content
[End]

For each section:
- Use appropriate Jinja2 structure.
- Return a Python dictionary mapping section_name to Jinja2 block.
- Use the same variable names as in the original content. Also use the same formatting as in the original content.if simple list has two or more in one line is example then use similar formatting for output and if one then one.
- The format comment should come before the Jinja2 content.

Examples:
- For name:
  {# format: scalar #}
  {{ name }}
- For simple list:
  {# format: simple_list #}
  {% for item in items %} \n  • {{ item }} \n  {% endfor %}
- For grouped data:
  {# format: grouped_dict #}
  {% for group, items in technical_skills.items() %} {{ group }}: {{ items | join(', ') }} {% endfor %}

- For structured list:
  {# format: structured_list #}
  {% if assignments %}\n{% for assignment in assignments %}\n{{ assignment.client }}, {{ assignment.location }} — {{ assignment.start_date }} to {{ assignment.end_date }}\n{% if assignment.title %}\nTitle: {{ assignment.title }}\n{% elif assignment.role %}\nRole: {{ assignment.role }}\n{% endif %}\nResponsibilities:\n{% for responsibility in assignment.responsibilities %}\n- {{ responsibility }}\n{% endfor %}\n{% if assignment.environment %}\nEnvironment: {{ assignment.environment }}\n{% endif %}\n{% endfor %}\n{% endif %}"

Return a dictionary like:
```python
{
  "name": "{# format: scalar #}\n{{ name }}",
  "summary": "...jinja block...",
  ...
}
```'''
    for section, content in sections.items():
        prompt += f"\n[Section:{section}]\n{content['text']}\n[End]"
    return prompt
# ====== STEP 3: Call GPT ======
def call_gpt(prompt):
    response = client.chat.completions.create(
        model=AZURE_OPENAI_DEPLOYMENT,
        messages=[{"role": "user", "content": prompt}],
        temperature=0
    )
    message = response.choices[0].message.content
    code_match = re.search(r"```(python|json)(.*?)```", message, re.DOTALL)
    return code_match.group(1).strip() if code_match else message.strip()

# ====== STEP 4: Safe Eval GPT Response ======
def safe_eval_dict(code_string):
    try:
        #if code_string.strip().startswith("data ="):
        if code_string.strip().startswith(("data =", "context =")):
            code_string = code_string.split("=", 1)[1].strip()
        return eval(code_string, {"__builtins__": {}}, {})
    except Exception as e:
        print("Failed to parse GPT response:", e)
        return {}


# ====== STEP 5: Strip Scalar Blocks ======
def strip_scalar_format_blocks(replacements):
    for key, block in replacements.items():
        if re.match(r"^\{# format: scalar #\}", block):
            replacements[key] = re.sub(r"^\{# format: scalar #\}\s*", "", block)
    return replacements

# ====== STEP 6: Replace sections and return base64 ======
def insert_multiline_jinja(para, jinja_text, style):
    if not para.runs:
        para.add_run()
    lines = [line.strip() for line in jinja_text.strip().splitlines() if line.strip()]
    for run in para.runs:
        run.clear()
    for i, line in enumerate(lines):
        run = para.add_run(line)
        if style:
            run.font.name = style.get("font")
            run.font.size = style.get("size")
            run.bold = style.get("bold")
            run.italic = style.get("italic")
            run.underline = style.get("underline")
        if i < len(lines) - 1:
            run.add_break()

def clean_extra_lines(doc):
    for para in doc.paragraphs:
        if re.fullmatch(r"[•●▪◦\.\s]*", para.text.strip()):
            p_element = para._element
            p_element.getparent().remove(p_element)



def replace_sections_in_docx_bytes(decoded_b64_docx, replacements, section_styles, output_path=None):
    # Check that decoded_b64_docx is bytes
    if not isinstance(decoded_b64_docx, (bytes, bytearray)):
        raise TypeError("decoded_b64_docx must be bytes")

    # Open the DOCX from bytes
    doc = Document(io.BytesIO(decoded_b64_docx))
    current_section = None
    inside_section = False

    for para in doc.paragraphs:
        if not isinstance(para.text, str):
            continue  # Skip bad paragraphs

        text = para.text.strip()

        if text.lower().startswith("[section:") and text.endswith("]"):
            current_section = text[9:-1].strip().lower().replace(" ", "_")
            inside_section = True
            para.text = ""

        elif text == "[End]" and current_section:
            jinja_block = replacements.get(current_section, "")
            if not isinstance(jinja_block, str):
                raise ValueError(f"Replacement for section '{current_section}' must be a string")

            # Format line handling
            format_line_match = re.search(r"^\{#.*?#\}", jinja_block.strip())
            if format_line_match:
                format_line = format_line_match.group(0)
                jinja_block = format_line + "\n" + re.sub(r"^\{#.*?#\}\s*", "", jinja_block.strip(), flags=re.DOTALL)

            style = section_styles.get(current_section)
            insert_multiline_jinja(para, jinja_block, style)

            current_section = None
            inside_section = False

        elif inside_section:
            for run in para.runs:
                run.clear()

    # Optional cleanup
    clean_extra_lines(doc)

    # Save modified doc
    doc.save(output_path)


# ====== ENTRY POINT FUNCTION ======
from docxtpl import DocxTemplate

def process_resume_to_jinja(input_b64_docx: bytes, output_path: str) -> str:
    template_doc = Document(BytesIO(input_b64_docx))    
    sections = extract_sections_from_docx_bytes(template_doc)
    prompt = build_prompt(sections)
    gpt_output = call_gpt_jinja(prompt)
    replacements = safe_eval_dict(gpt_output)
    #replacements = strip_scalar_format_blocks(replacements)
    section_styles = {k: v["style"] for k, v in sections.items()}
    # Ensure all replacement values are strings
    for key, value in replacements.items():
        if isinstance(value, list):
            replacements[key] = "\n".join(str(v) for v in value)
        elif not isinstance(value, str):
            replacements[key] = str(value)

    # Replace with Jinja blocks
    replace_sections_in_docx_bytes(input_b64_docx, replacements, section_styles, output_path)
   
# -------------------------------
# Entry Point
# -------------------------------
if __name__ == "__main__":
    #if resume generator from template
    #resume_path = r"C:\\Resumes\\JabezGray.pdf"
    #template_path = r"C:\\Resumes\\AgreeYa_template_jinja.docx"
    #output_path = r"C:\\Resumes\\output\\JabezGray.docx"

    #with open(resume_path, "rb") as file:
    #    resume_bytes = file.read()
    #with open(template_path, "rb") as file:
    #    template_bytes = file.read()
    #extension = os.path.splitext(resume_path)[1]  # Includes the dot, e.g. '.pdf'

    #process_resume(resume_bytes, template_bytes, output_path, extension)

    #if template generator 
    output_path = r"C:\Resumes\generated_jinja_template2.docx"
    resume_path = r"C:\Resumes\Cox_JCI 1 (1).docx"
    with open(resume_path, "rb") as file:
        resume_bytes = file.read()    
    process_resume_to_jinja(resume_bytes, output_path)


