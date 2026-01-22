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
import tiktoken
from io import BytesIO
from docx import Document
from PyPDF2 import PdfReader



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

TEMPLATE_EXTRACTION_RULES = {
    "agreeya resume template": {
        "summary_rule": "- If the field is 'summary' or an equivalent, synthesize a professional summary based on the resume content.",
        "highlights_rule": "",
        "conditional_fields_rule": "",
        "conditional_fields": []
    },
    "amgen resume template": {
        "summary_rule": "- If the field is 'summary' or an equivalent, extract it exactly as written in the resume without changing any text.",
        "highlights_rule": "- If the field is 'key_highlights' or an equivalent: if the 'key_highlights' section does NOT exist in the raw resume, do NOT include the 'key_highlights' field in your JSON output at all (omit it completely, don't set it to empty array). If it exists, extract all points exactly as written in the resume without removing, merging, or rephrasing any items.",
        "assignment_client_rule": """
        MANDATORY CLIENT RULE (AMGEN ONLY):
        - If a company or client name appears anywhere above the role/title,
        it MUST be extracted as "client".
        - Client must NEVER be merged into location, dates, or title.
        - Client must always be preserved even if it appears on the same line
        as location and dates.
        """,
        "conditional_fields_rule" :"""
        CRITICAL CONDITIONAL FIELD RULE - READ CAREFULLY:

        The following fields should ONLY be extracted if they have an EXPLICIT section heading in the resume:

        For 'key_highlights':
        - ONLY extract if you find a heading like: "Key Highlights", "Highlights", "Career Highlights", "Professional Highlights"
        - DO NOT extract bullet points from other sections (like responsibilities, summary, or experience)
        - DO NOT create this field by synthesizing content from other sections
        - If NO such heading exists → COMPLETELY OMIT this field from JSON

        For 'select_achievements':
        - ONLY extract if you find a heading like: "Select Achievements", "Achievements", "Notable Achievements"
        - DO NOT extract accomplishments from experience/responsibilities sections
        - If NO such heading exists → COMPLETELY OMIT this field from JSON

        For 'signature_strengths':
        - ONLY extract if you find a heading like: "Signature Strengths", "Strengths", "Core Strengths"
        - DO NOT extract skills from other sections
        - If NO such heading exists → COMPLETELY OMIT this field from JSON

        VERIFICATION STEP: Before including any of these fields in your JSON output, verify that:
        1. An explicit section heading exists in the resume
        2. You are copying content from under that heading only
        3. You are NOT repurposing content from responsibilities, summary, or other sections
        """,
        "conditional_fields": ["key_highlights", "select_achievements", "signature_strengths"],
        "synonym_map": {
            "select_achievements": [
                "select achievements", "achievements", "notable achievements",
                "selected achievements", "career achievements", "professional achievements"
            ],
            "signature_strengths": [
                "signature strengths", "strengths", "core strengths",
                "professional strengths", "key strengths"
            ],
            "key_highlights": [
                "key highlights", "highlights", 
                "professional highlights"
            ],
             "description": [
                "description", "project description", "assignment description"
            ],
            "project": [
                "project", "project name", "project title"
    ]
        }
    },
    "verizon resume template": {
        "summary_rule": "- If the field is 'summary' or an equivalent, extract it exactly as written in the resume without changing any text.",
        "highlights_rule": "- If the field is 'key_highlights' or an equivalent, extract all points exactly as written in the resume without removing, merging, or rephrasing any items.",
        "conditional_fields_rule": "- If the field is 'project_abstract', 'description', or 'project_description', extract the value exactly as written in the resume. Do not rename or rephrase the label; keep the same label that appears in the resume.",
        "conditional_fields": [
            "project_abstract",
            "description",
            "project_description"
        ],
        "synonym_map": {
            "project_abstract": ["project abstract", "abstract", "description", "project description"],
            "description": ["description", "project description", "project abstract", "abstract"],
            "project_description": ["project description", "description", "project abstract", "abstract"]
        }
    },
    "default": {
        "summary_rule": "- If the field is 'summary' or an equivalent, extract it exactly as written in the resume without changing any text.",
        "highlights_rule": "- If the field is 'key_highlights' or an equivalent, extract all points exactly as written in the resume without removing, merging, or rephrasing any items.",
        "conditional_fields_rule": "",
        "conditional_fields": []
    }
}

def get_extraction_rules(template_type):
    """Get template-specific extraction rules."""
    return TEMPLATE_EXTRACTION_RULES.get(template_type.lower(), TEMPLATE_EXTRACTION_RULES["default"])

def build_field_instruction_with_synonyms(field_name, rules):
    """Build instruction for a field including its synonyms."""
    synonym_map = rules.get('synonym_map', {})
    
    if field_name in synonym_map:
        synonyms = synonym_map[field_name]
        synonym_list = '", "'.join(synonyms)
        return f'- "{field_name}" (also look for: "{synonym_list}")'
    return f'- "{field_name}"'

# -------------------------------
# Resume/Template Helpers
# -------------------------------
def extract_text_from_bytes(data: bytes, extension: str, template_type: str):
    extension = extension.lower()
    is_amgen = template_type.lower() == "amgen resume template"

    if extension == ".docx":
        doc = Document(BytesIO(data))
        # lines = [" ".join(run.text.strip() for run in para.runs if run.text.strip()) for para in doc.paragraphs if para.text.strip()]
        lines = []
        for para in doc.paragraphs:
            text = "".join(run.text for run in para.runs).strip()
            if not text:
                continue

            if is_amgen:
                lines.extend(normalize_and_split_heading(text))
            else:
                lines.append(text)

        for table in doc.tables:
            for row in table.rows:
                row_text = [
                    "".join(p.text for p in cell.paragraphs).strip()
                    for cell in row.cells
                ]
                if any(row_text):
                    lines.append(" | ".join(row_text))

        return "\n".join(lines)
    
    elif extension == ".pdf":
        reader = PdfReader(BytesIO(data))
        lines = []

        for page in reader.pages:
            raw_text = page.extract_text() or ""
            for line in raw_text.splitlines():
                if not line.strip():
                    continue

                if is_amgen:
                    lines.extend(normalize_and_split_heading(line))
                else:
                    lines.append(line.strip())

        return "\n".join(lines)
    raise ValueError("Unsupported file format")

def normalize_and_split_heading(text: str):
    """
    Converts headings like:
    • Communication & Leadership: A, B, C
    into:
    Communication Leadership:
    A, B, C
    Also replaces '&' in content with a single space.
    """

    # Normalize unicode spaces + tabs
    text = re.sub(
        r"[\u00A0\u1680\u180e\u2000-\u200a\u202f\u205f\u3000\t]+",
        " ",
        text
    )
    text = re.sub(r" {2,}", " ", text).strip()

    # Match: • A & B: content
    match = re.match(r"^•\s*(.+?)\s*&\s*(.+?):\s*(.+)$", text)

    if match:
        left, right, body = match.groups()
        body = re.sub(r"\s*&\s*", " ", body)
        body = re.sub(r" {2,}", " ", body).strip()
        return [
            f"{left} {right}:",
            body
        ]

    # Default normalization
    text = re.sub(r"\s*&\s*", " ", text)
    text = re.sub(r" {2,}", " ", text).strip()
    return [text]


def clean_json_text(text):
    if text.startswith("```json") or text.startswith("```"):
        return "\n".join(text.split("\n")[1:-1]).strip()
    return text.strip()

def section_exists(resume_text, possible_headings):
    text = resume_text.lower()

    for h in possible_headings:
        # match heading as a standalone line (very important)
        pattern = rf"(^|\n)\s*{re.escape(h.lower())}\s*($|\n|:)"
        if re.search(pattern, text):
            return True

    return False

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
    pattern = rf'{{% for .* in {re.escape(field_name)} %}}(.*?){{% endfor %}}'
    matches = re.findall(pattern, template_text, re.DOTALL)
    if matches:
        body = matches[0]
        summary_fields = re.findall(r'{{\s*[^.]*\.(\w+)\s*}}', body)

    return list(set(summary_fields))

# -------------------------------
# Combined Field Extraction
# -------------------------------
def extract_combined_fields(field_type_pairs, resume_text, template_type, logger=None):
    rules = get_extraction_rules(template_type)
    conditional_fields = rules.get('conditional_fields', [])
    synonym_map = rules.get('synonym_map', {})
    filtered_pairs = []
    omitted_fields = []

    for field, field_type in field_type_pairs:
        if field in conditional_fields:
            possible_headings = synonym_map.get(field, [field.replace('_', ' ')])
            if section_exists(resume_text, possible_headings):
                filtered_pairs.append((field, field_type))
            else:
                omitted_fields.append(field)
        else:
            filtered_pairs.append((field, field_type))
    
    # Use filtered pairs instead of original
    field_type_pairs = filtered_pairs
    field_map = {}
    for f, t in field_type_pairs:
        field_map.setdefault(t, []).append(f)

    sections = []
    for t, fields in field_map.items():
        field_list = "\n".join(build_field_instruction_with_synonyms(f, rules) for f in fields)
        if t == "scalar":
            sections.append(f"Scalar fields:\n{field_list}")
        elif t == "simple_list":
            sections.append(f"Simple list fields:\n{field_list}")
        elif t == "grouped_dict":
            sections.append(f"Grouped dictionary fields:\n{field_list}")

    template_rules = f"{rules['summary_rule']}"
    if rules['highlights_rule']:
        template_rules += f"\n{rules['highlights_rule']}"
    if rules['conditional_fields_rule']:
        template_rules += f"\n{rules['conditional_fields_rule']}"

    label_extraction_rules = """
    SPECIAL RULE FOR SECTION LABELS:
    - When extracting 'select_achievements', 'signature_strengths', or 'key_highlights':
    * Find the EXACT heading text from the resume (e.g., "Notable Achievements", "Core Strengths")
    * Store both the content AND the original label
    * Return TWO keys in JSON for each:
        - "select_achievements": [...list of items...]
        - "select_achievements_label": "Notable Achievements" (exact heading from resume)
    * Same pattern for signature_strengths and key_highlights
    * If the section doesn't exist, omit BOTH keys entirely
    """

    education_rule = """
    FOR THE FIELD "education":
    - Always return as a LIST of objects.
    - Each object MUST have keys: "degree", "institute", "city", "state", "year"
    - Do NOT return as a string or free text.
    - Preserve the order in the resume.
    - If any value is missing, set it to empty string.
    - If the education section is in uppercase, convert to title case.
    """

    prompt = f"""
You are a resume parser.

Extract the following fields from the resume and return a JSON object. Use the exact field names as listed below.
CRITICAL RULE - DO NOT GENERATE OR INFER ANY CONTENT:
- Extract ONLY what explicitly exists in the resume with matching section headings
- DO NOT create, generate, synthesize, or infer any content
- DO NOT extract content from other sections and put it under different headings
- If a section heading does not exist in the resume, COMPLETELY OMIT that field from the JSON
- Empty fields, null values, or AI-generated content are strictly prohibited
For each field:
- First, try to extract the field using exact name matches or semantic equivalents 
  (e.g., "location" could appear as "address", "current location", etc.).
- If a field is not directly found, return an empty string, list, or dictionary depending on the field type.

EXAMPLE OF WHAT NOT TO DO:
WRONG: If resume has responsibilities like "Oversaw day-to-day progress..." under EXPERIENCE section,
          DO NOT move these to "key_highlights" field just because they seem important.
          
CORRECT: Only extract "key_highlights" if there's an actual "KEY HIGHLIGHTS" heading in the resume.
{template_rules}
{label_extraction_rules}
{education_rule}
- For scalar fields: if not found, return an empty string .
- For simple list fields: if not found, return an empty list [].
- For grouped dictionary fields: if not found, return an empty dictionary {{}} .

For the field "technical_skills" or equivalent labels such as
"Technical Skills", "Technical Proficiencies", "Skills", "IT Skills", "Technical Environment":
STRICT RULE – PRESERVE EVERY CHARACTER:  
  1. Extract ONLY the content under the explicit section in the resume.
     - Do NOT extract text from work experience, projects, job responsibilities, achievements, company names, or any other section. 
     - Only take text that appears under a clearly labeled "Technical Skills" (or equivalent) section.
     - Only consider sections that are explicitly labeled with "Technical Skills", "Technical Proficiencies", "Skills", "IT Skills", or "Technical Environment". Do NOT consider sections like "General Background", "Training", "Certifications", or any similar sections.
  2. Copy it EXACTLY as it appears, including headings, bullets, line breaks, spacing, and punctuation.
     - If the section contains clear headings or categories (like ".Net Technologies", "Language", "Web Technologies"), convert each heading into a dictionary key and the corresponding skills into a list of strings.
     - Example:
       {{
         ".Net Technologies": ["ASP.NET", "ASP", "Web Services", "Windows Forms", "ADO.NET", "AJAX"],
         "Language": ["C#", "VB.NET", "C", "SQL"]
       }}
  3. DO NOT extract, generate, infer, or combine any skills from:
     - Work experience/employment history
     - Projects or project descriptions
     - Job responsibilities, achievements, or context
     - Company names, employer tools, or environment
  4. STRICT RULE: Do NOT output lists like "FedEx: …", "Ford Motor Company: …", or any similar company-based skill lists.
  5. If the section does not exist, return an empty dictionary {{}}.

- For the field "project":
  Extract ONLY if the resume explicitly contains the exact label
  "Project:", "Project Name:", or "Project Title:".
  The value must be taken ONLY from the text immediately following that label.
  If none of these labels exist OR if the text after the label is blank, return an empty string.
  DO NOT guess, infer, rephrase, or generate project values from job responsibilities or context.

- For the field "project_abstract":
  Extract ONLY if the resume explicitly contains the exact label
  "Project Abstract:" or "Abstract:".
  The value must be taken ONLY from the text immediately following that label.
  If neither of these labels exists OR if the text after the label is blank, return an empty string.
  DO NOT rewrite job roles, descriptions, or summaries as an abstract.
  DO NOT infer or generate new abstract text.

FINAL STRICT RULE FOR ALL DATE FIELDS:
- Every month must always be formatted as the first three letters only + space + 4-digit year (e.g., Jan 2020, Apr 2023).
- If the resume contains full month names such as "January 2020" or "November 2021", convert them to "Jan 2020" and "Nov 2021".
- If the resume contains numeric formats (e.g., 01/2021, 2021-04), convert them to "Jan 2021", "Apr 2021" using the correct month.
- Do NOT return full month names under any circumstances.
- Do NOT return numeric formats under any circumstances.
- The value "Present" is allowed and must not be changed.
- Before returning the JSON, verify that every month has exactly 3 alphabet letters. If not, correct it before returning.

IMPORTANT:
- Return ONLY the JSON object. Do not include any explanations, commentary, or extra text.
- Do NOT generate any information that is not explicitly present in the resume.

Always return a valid JSON object where:
- Scalar fields are string values
- Simple list fields are lists of strings
- Grouped dictionary fields are nested dictionaries with string lists
- Education MUST always be a list of objects with keys: degree, institute, city, state, year


Example format:
{{
  "scalar_field": "...",
  "simple_list_field": ["...", "..."],
  "grouped_dict_field": {{
    "Group": ["item1", "item2"]
  }}
  ,
  "education": [
    {{
      "degree": "...",
      "institute": "...",
      "city": "...",
      "state": "...",
      "year": "..."
    }}
  ]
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
def extract_assignment_summaries(resume_text, summary_fields, template_type="default", logger=None):
    rules = get_extraction_rules(template_type)
    # is_amgen = template_type.lower() == "amgen resume template"
    STRICT_TEMPLATES = {"amgen resume template", "verizon resume template"}
    is_strict = template_type.lower() in STRICT_TEMPLATES

    conditional_fields = rules.get('conditional_fields', []) if is_strict else []
    synonym_map = rules.get('synonym_map', {}) if is_strict else {} 

    # -------------------------
    # STEP 1: Filter summary fields (Amgen only)
    # -------------------------
    filtered_summary_fields = []
    for field in summary_fields:
        if is_strict and field in conditional_fields:
            possible_headings = synonym_map.get(field, [field.replace('_', ' ')])
            if section_exists(resume_text, possible_headings):
                filtered_summary_fields.append(field)
            else:
                print(f"⚠️ OMITTING assignment field '{field}' (no real section found)")
        else:
            filtered_summary_fields.append(field)

    summary_fields = filtered_summary_fields

    # -------------------------
    # STEP 2: Build prompt
    # -------------------------
    assignment_client_rule = rules.get("assignment_client_rule", "")
    bullet_fields = "\n".join(f"- {f}" for f in summary_fields)
    field_json = ",\n".join(f'      "{f}": "..."' for f in summary_fields)

    conditional_instructions = ""
    if is_strict:
        if 'project' in summary_fields:
            conditional_instructions += """
- "project": Only include if the resume contains the exact label "Project:", "Project Name:", or "Project Title:" followed by non-empty text. Otherwise, OMIT this field entirely from the JSON.
"""
        if 'description' in summary_fields:
            conditional_instructions += """
- "description": Only include if the resume contains the exact label "Description:", "Project Abstract", or "Project Description:" followed by non-empty text. Otherwise, OMIT this field entirely from the JSON.
"""

    prompt = f"""
You are a resume parser.

Extract a list of job assignments summaries from the resume. For each assignment, include:

{assignment_client_rule}

- Include only fields that exist and have non-empty values.
- Never invent or infer any content.
- Always return compact, valid JSON.

Fields to extract:
{bullet_fields}

{conditional_instructions}

STRICT RULES FOR DATE FIELDS:
- Convert every month to its 3-letter abbreviation + space + year (e.g., Jan 2021, Apr 2023).
- Do NOT allow full month names or numeric formats.
- "Present" is allowed.
- Verify every month has exactly 3 letters.
- Always extract start_date and end_date from the same line if the resume places both on one line.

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

    # -------------------------
    # STEP 3: GPT call
    # -------------------------
    try:
        result = json.loads(call_gpt(prompt))
        summaries = result.get("summaries", [])
    except Exception as e:
        print(f"Failed to extract summaries: {e}")
        return []

    # -------------------------
    # STEP 4: HARD CLEAN (Amgen only) 🚨
    # -------------------------
    if is_strict:
        for s in summaries:
            for f in list(s.keys()):
                if f in conditional_fields:
                    possible_headings = synonym_map.get(f, [f.replace("_", " ")])
                    if not section_exists(resume_text, possible_headings):
                        del s[f]

    return summaries

def extract_assignment_details(summary, resume_text, template_type="default", logger=None):
    prompt = f"""
You are a resume parser.

Based on the following summary:
{json.dumps(summary, indent=2)}

Extract the full assignment details from the resume including:
- {"\n- ".join(summary.keys())}
- responsibilities (as a bullet list)

CRITICAL RULES:
- ONLY extract fields that are in the summary above
- DO NOT add any fields that are not in the summary
- Especially for "description": ONLY include if it was in the summary above
- DO NOT generate, infer, or synthesize any "description" field
- DO NOT use responsibilities as description

MANDATORY EXTRACTION REQUIREMENTS:

1. RESPONSIBILITIES - THIS IS CRITICAL:
   - You MUST find and extract ALL responsibility bullet points for this specific assignment
   - Look for bullets that appear AFTER the job title and BEFORE the next assignment
   - Responsibilities are typically marked with bullets (•, -, *) or dashes
   - Extract EVERY SINGLE bullet point exactly as written
   - Each bullet should be a separate string in the array
   - NEVER return empty responsibilities array unless the resume truly has none
   - DO NOT summarize or combine bullets - extract each one separately

OPTIONAL FIELDS:
- Include "environment" ONLY if it explicitly exists in the resume under technologies, tools, platforms, or environment used.
- Do NOT invent, infer, or generate an environment if it is missing.
- If missing, completely omit the "environment" key from the JSON.


FINAL DATE NORMALIZATION RULE (SUPER HARD):
Before returning the JSON, RE-SCAN every field in the output.
 
If ANY date contains a full month name (January–December), you MUST:
- Replace it with the 3-letter abbreviation:
  January→Jan, February→Feb, March→Mar, April→Apr, May→May,
  June→Jun, July→Jul, August→Aug, September→Sep, October→Oct,
  November→Nov, December→Dec
 
Examples of required corrections:
- "July 2024" → "Jul 2024"
- "August 2021" → "Aug 2021"
- "September 2020" → "Sep 2020"
 
If ANY date contains digits instead of letters (e.g., 07/2024, 2024-07):
- Convert it to "Jul 2024" using correct month.
 
This correction MUST be done AFTER extraction, right before output.
If ANY date does not follow the exact pattern "[A-Z][a-z][a-z] YYYY", FIX IT.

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
def process_resume(resume_bytes, template_bytes, output_path, resume_ext, template_type, template_ext=".docx"):
    resume_text = extract_text_from_bytes(resume_bytes, resume_ext, template_type)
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
        if field_type == "structured_list":
            structured_fields.append(field)
        else:
            scalar_like_fields.append((field, field_type))

    context = extract_combined_fields(scalar_like_fields, resume_text, template_type)

    rules = get_extraction_rules(template_type)
    conditional_fields = rules.get('conditional_fields', [])

    for field, field_type in scalar_like_fields:
        if field not in context:
            if field in conditional_fields:
                continue
            context[field] = "" if field_type == "scalar" else [] if field_type == "simple_list" else {}

    for field in structured_fields:
        summary_fields = extract_assignment_summary_fields(template_text,field)
        summaries = extract_assignment_summaries(resume_text, summary_fields, template_type)
        context[field] = []
        for summary in summaries:
            detail = extract_assignment_details(summary, resume_text, template_type)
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
    resume_path = r"C:\\Resumes\\MohamedAshraff - Copy.docx"
    template_path = r"C:\\Resumes\\AgreeYa_template_jinja - Copy.docx"
    output_path = r"C:\\Resumes\\output\\MohamedAshraff.docx"

    with open(resume_path, "rb") as file:
        resume_bytes = file.read()
    with open(template_path, "rb") as file:
        template_bytes = file.read()
    extension = os.path.splitext(resume_path)[1]  # Includes the dot, e.g. '.pdf'

    process_resume(resume_bytes, template_bytes, output_path, extension)

    #if template generator 
    #output_path = r"C:\Resumes\generated_jinja_template2.docx"
    #resume_path = r"C:\Resumes\Cox_JCI 1 (1).docx"
    #with open(resume_path, "rb") as file:
    #    resume_bytes = file.read()
    #process_resume_to_jinja(resume_bytes, output_path)


