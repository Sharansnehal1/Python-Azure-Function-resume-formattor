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

# ====== STEP 1: Extract Sections ======
def extract_sections_from_docx(path):
    doc = Document(path)
    text = ""
    for para in doc.paragraphs:
        text += para.text + "\n"

    matches = re.findall(r"\[Section:(.*?)\](.*?)(?=\[Section:|\[End\])", text, re.DOTALL)
    sections = {}
    for key, value in matches:
        key = key.strip().lower().replace(" ", "_")
        sections[key] = value.strip()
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
- Return a Python dictionary mapping section_name to a Jinja2 block.
- Place the format comment (e.g., {# format: ... #}) **before** the actual Jinja block.

Examples:
- For name:
  {# format: scalar #}
  {{ name }}

- For bullet list:
  {# format: simple_list #}
  {% for item in summary %} • {{ item }} {% endfor %}

- For grouped data:
  {# format: grouped_dict #}
  {% for group, items in technical_skills.items() %} {{ group }}: {{ items | join(', ') }} {% endfor %}


Return a dictionary like:
```python
{
  "name": "{# format: scalar #}\\n{{ name }}",
  "summary": "{# format: simple_list #}\\n{% for item in summary %} • {{ item }} {% endfor %}",
  ...
}
```'''
    for section, content in sections.items():
        prompt += f"\n[Section:{section}]\n{content}\n[End]"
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

# ====== STEP 5: Replace Sections in DOCX (with formatting) ======
def replace_sections_in_docx(input_path, output_path, replacements):
    doc = Document(input_path)
    current_section = None
    inside_section = False

    def insert_multiline_jinja(para, jinja_text):
        # Fallback formatting from first run
        if not para.runs:
            para.add_run()
        base_run = para.runs[0]
        style = {
            "font": base_run.font.name,
            "size": base_run.font.size,
            "bold": base_run.bold,
            "italic": base_run.italic,
            "underline": base_run.underline,
        }

        # Clear paragraph text and remove previous formatting artifacts
        for run in para.runs:
            run.clear()

        # Add formatted Jinja lines
        lines = [line.strip() for line in jinja_text.strip().splitlines() if line.strip()]
        for i, line in enumerate(lines):
            run = para.add_run(line)
            run.font.name = style["font"]
            run.font.size = style["size"]
            run.bold = style["bold"]
            run.italic = style["italic"]
            run.underline = style["underline"]
            if i < len(lines) - 1:
                run.add_break()

    for para in doc.paragraphs:
        text = para.text.strip()

        if text.lower().startswith("[section:") and text.endswith("]"):
            current_section = text[9:-1].strip().lower().replace(" ", "_")
            inside_section = True
            para.text = ""

        elif text == "[End]" and current_section:
            jinja_block = replacements.get(current_section, "")
            insert_multiline_jinja(para, jinja_block)
            current_section = None
            inside_section = False

        elif inside_section:
            # Clear all text
            for run in para.runs:
                run.clear()
                para.text = ""

                # Reset paragraph style to remove bullet/number formatting
                try:
                    para.style = doc.styles['Normal']
                except:
                   pass

    clean_extra_lines(doc)
    doc.save(output_path)
    print(f"\n✅ Jinja template saved to: {output_path}")

def clean_extra_lines(doc):
    for para in doc.paragraphs:
        stripped = para.text.strip()

        # Delete paragraphs that are only dots, bullets, or whitespace
        if re.fullmatch(r"[•●▪◦\.\s]*", stripped):
            p_element = para._element
            p_element.getparent().remove(p_element)

# ====== MAIN PIPELINE ======
def main():
    print("📄 Extracting sections from DOCX...")
    sections = extract_sections_from_docx(INPUT_DOCX_PATH)

    print("🤖 Sending to GPT for Jinja2 conversion...")
    prompt = build_prompt(sections)
    #gpt_output = call_gpt(prompt)
    gpt_output = '{\n  "name": "{# format: scalar #}\\n{{ name }}",\n  "summary": "{# format: simple_list #}\\n{% for item in summary %} • {{ item }} {% endfor %}",\n  "education_certification_training": "{# format: simple_list #}\\n{% for item in education_certification_training %} • {{ item }} {% endfor %}",\n  "technical_skills": "{# format: grouped_dict #}\\n{% for group, items in technical_skills.items() %} {{ group }}: {{ items | join(\', \') }} {% endfor %}",\n  "major_assignments": "{# format: grouped_dict #}\\n{% for assignment in major_assignments %} {{ assignment.company }} {{ assignment.location }} {{ assignment.date_range }}\\n\\n{{ assignment.title }}\\n\\nResponsibilities:\\n\\n{% for responsibility in assignment.responsibilities %} • {{ responsibility }} {% endfor %} {% endfor %}"\n}'

    print("🧠 Parsing GPT response...")
    replacements = safe_eval_dict(gpt_output)

    if not replacements:
        print("❌ No replacements generated.")
        return

    print("📝 Replacing content in DOCX (with formatting)...")
    replace_sections_in_docx(INPUT_DOCX_PATH, OUTPUT_DOCX_PATH, replacements)

if __name__ == "__main__":
    main()
