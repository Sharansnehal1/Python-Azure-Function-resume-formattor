import openai
import re
from docx import Document

# ====== CONFIG ======
AZURE_OPENAI_API_KEY = "57177504974f4839b4057827f0046cb3"
AZURE_OPENAI_ENDPOINT = "https://azureopenaistudio1.openai.azure.com/"
AZURE_OPENAI_DEPLOYMENT = "gpt-4o"
AZURE_OPENAI_API_VERSION = "2024-02-01"

INPUT_DOCX_PATH = r"C:\Resumes\Cox_JCI 1 (1).docx"
OUTPUT_DOCX_PATH = r"C:\Resumes\generated_jinja_template.docx"

# ====== SETUP CLIENT ======
client = openai.AzureOpenAI(
    api_key=AZURE_OPENAI_API_KEY,
    api_version=AZURE_OPENAI_API_VERSION,
    azure_endpoint=AZURE_OPENAI_ENDPOINT
)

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

# ====== STEP 1: Extract Sections with Style ======
def extract_sections_from_docx(path):
    doc = Document(path)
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

# ====== STEP 3: Send Prompt to GPT ======
def call_gpt(prompt):
    response = client.chat.completions.create(
        model=AZURE_OPENAI_DEPLOYMENT,
        messages=[{"role": "user", "content": prompt}],
        temperature=0
    )
    message = response.choices[0].message.content
    code_match = re.search(r"```python(.*?)```", message, re.DOTALL)
    return code_match.group(1).strip() if code_match else message.strip()

# ====== STEP 4: Safely Evaluate Dictionary ======
def safe_eval_dict(code_string):
    try:
        return eval(code_string, {"__builtins__": {}}, {})
    except Exception as e:
        print("❌ Failed to parse GPT response:", e)
        print("Raw code:\n", code_string)
        return {}

# ====== STEP 5: Replace Sections in DOCX ======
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

def replace_sections_in_docx(input_path, output_path, replacements, section_styles):
    doc = Document(input_path)
    current_section = None
    inside_section = False

    for para in doc.paragraphs:
        text = para.text.strip()

        if text.lower().startswith("[section:") and text.endswith("]"):
            current_section = text[9:-1].strip().lower().replace(" ", "_")
            inside_section = True
            para.text = ""

        elif text == "[End]" and current_section:
            jinja_block = replacements.get(current_section, "")
            # Move format line before Jinja content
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
            try:
                para.style = doc.styles['Normal']
            except:
                pass

    clean_extra_lines(doc)
    doc.save(output_path)
    print(f"\n✅ Jinja template saved to: {output_path}")

# ====== STEP 6: Clean Empty Bullet Paragraphs ======
def clean_extra_lines(doc):
    for para in doc.paragraphs:
        if re.fullmatch(r"[•●▪◦\.\s]*", para.text.strip()):
            p_element = para._element
            p_element.getparent().remove(p_element)

# ====== MAIN ======
def main():
    sections = extract_sections_from_docx(INPUT_DOCX_PATH)
    prompt = build_prompt(sections)
    gpt_output = call_gpt(prompt)   

    #gpt_output='{\n  "name": "{# format: scalar #}\\n{{ name }}",\n  "summary": "{# format: simple_list #}\\n{% for item in summary %} • {{ item }} {% endfor %}",\n  "education_certification_training": "{# format: simple_list #}\\n{% for item in education_certification_training %} • {{ item }} {% endfor %}",\n  "technical_skills": "{# format: grouped_dict #}\\n{% for group, items in technical_skills.items() %} {{ group }}: {{ items | join(\', \') }} {% endfor %}",\n  "major_assignments": "{# format: structured_list #}\\n{% if assignments %}\\n{% for assignment in assignments %}\\n{{ assignment.client }}, {{ assignment.location }} — {{ assignment.start_date }} to {{ assignment.end_date }}\\n{% if assignment.title %}\\nTitle: {{ assignment.title }}\\n{% elif assignment.role %}\\nRole: {{ assignment.role }}\\n{% endif %}\\nResponsibilities:\\n{% for responsibility in assignment.responsibilities %}\\n- {{ responsibility }}\\n{% endfor %}\\n{% if assignment.environment %}\\nEnvironment: {{ assignment.environment }}\\n{% endif %}\\n{% endfor %}\\n{% endif %}"\n}'
    #gpt_output = '{\n  "name": "{# format: scalar #}\\n{{ name }}",\n  "location": "{# format: scalar #}\\n{{ location }}",\n  "professional_summary": "{# format: simple_list #}\\n{% for item in professional_summary %} • {{ item }} {% endfor %}",\n  "education": "{# format: simple_list #}\\n{% for item in education %} {{ item }} {% endfor %}",\n  "certification": "{# format: simple_list #}\\n{% for item in certification %} {{ item }} {% endfor %}",\n  "skills": "{# format: simple_list #}\\n{% for item in skills %} {{ item }} {% endfor %}",\n  "work_experience": "{# format: structured_list #}\\n{% if work_experience %}\\n{% for job in work_experience %}\\n{{ job.company }}, {{ job.city }}, {{ job.state }} — {{ job.start_date }} to {{ job.end_date }}\\n{% if job.title %}\\nTitle: {{ job.title }}\\n{% endif %}\\nResponsibilities:\\n{% for responsibility in job.responsibilities %}\\n- {{ responsibility }}\\n{% endfor %}\\n{% endfor %}\\n{% endif %}"\n}'
    #gpt_output='{\n  "name": "{# format: scalar #}\\n{{ name }}",\n  "location": "{# format: scalar #}\\n{{ location }}",\n  "professional_summary": "{# format: simple_list #}\\n{% for task in professional_summary %}\\n• {{ task }}\\n{% endfor %}",\n  "education": "{# format: simple_list #}\\n{% for degree in education %}\\n• {{ degree }}\\n{% endfor %}",\n  "training_license": "{# format: simple_list #}\\n{% for training in training_license %}\\n• {{ training }}\\n{% endfor %}",\n  "skills": "{# format: simple_list #}\\n{% for skill in skills %}\\n• {{ skill }}\\n{% endfor %}",\n  "work_experience": "{# format: structured_list #}\\n{% if work_experience %}\\n{% for job in work_experience %}\\n{{ job.company }}, {{ job.city }}, {{ job.state }} — {{ job.start_date }} to {{ job.end_date }}\\n{% if job.title %}\\nTitle: {{ job.title }}\\n{% endif %}\\nResponsibilities:\\n{% for responsibility in job.responsibilities %}\\n- {{ responsibility }}\\n{% endfor %}\\n{% endfor %}\\n{% endif %}"\n}'
    #gpt_output='{\n  "name": "{# format: scalar #}\\n{{ name }}",\n  "location": "{# format: scalar #}\\n{{ location }}",\n  "professional_summary": "{# format: simple_list #}\\n{% for task in professional_summary %}\\n• {{ task }} •{{ task }}\\n{% endfor %}",\n  "education": "{# format: simple_list #}\\n{% for degree in education %}\\n• {{ degree }}\\n{% endfor %}",\n  "training_license": "{# format: simple_list #}\\n{% for training in training_license %}\\n• {{ training }}\\n{% endfor %}",\n  "skills": "{# format: simple_list #}\\n{% for skill in skills %}\\n• {{ skill }}\\n{% endfor %}",\n  "work_experience": "{# format: structured_list #}\\n{% if work_experience %}\\n{% for job in work_experience %}\\n{{ job.company }}, {{ job.city }}, {{ job.state }}\\t\\t\\t\\t\\t\\t{{ job.start_date }} – {{ job.end_date }}\\n{{ job.title }}\\n\\nResponsibilities:\\n{% for responsibility in job.responsibilities %}\\n- {{ responsibility }}\\n{% endfor %}\\n{% endfor %}\\n{% endif %}"\n}'
    replacements = safe_eval_dict(gpt_output)
    replacements = strip_scalar_format_blocks(replacements)
    if not replacements:
        print("❌ No replacements generated.")
        return
    section_styles = {k: v["style"] for k, v in sections.items()}
    replace_sections_in_docx(INPUT_DOCX_PATH, OUTPUT_DOCX_PATH, replacements, section_styles)


def strip_scalar_format_blocks(replacements):
    for key, block in replacements.items():
        if re.match(r"^\{# format: scalar #\}", block):
            replacements[key] = re.sub(r"^\{# format: scalar #\}\s*", "", block)
    return replacements

if __name__ == "__main__":
    main()
