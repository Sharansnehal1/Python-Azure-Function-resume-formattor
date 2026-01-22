import os
import json
import re
from io import BytesIO
from docx import Document
from docxtpl import DocxTemplate
from PyPDF2 import PdfReader
from openai import AzureOpenAI
import tiktoken

def load_local_settings():
    try:
        with open("local.settings.json", "r") as f:
            settings = json.load(f)
            for key, value in settings["Values"].items():
                os.environ[key] = value
    except:
        pass

load_local_settings()

client = AzureOpenAI(
    api_key=os.getenv("AZURE_OPENAI_API_KEY"),
    api_version=os.getenv("AZURE_OPENAI_API_VERSION"),
    azure_endpoint=os.getenv("AZURE_OPENAI_ENDPOINT")
)

AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT")
MAX_TOKENS = 3500

encoding = tiktoken.encoding_for_model("gpt-4o")

def count_tokens(text):
    return len(encoding.encode(text))

def call_gpt(prompt):
    response = client.chat.completions.create(
        model=AZURE_OPENAI_DEPLOYMENT,
        messages=[{"role":"system","content":"You are a helpful resume parser."},{"role":"user","content":prompt}],
        temperature=0
    )
    message = response.choices[0].message.content.strip()
    if message.startswith("```json") or message.startswith("```"):
        message = "\n".join(message.split("\n")[1:-1]).strip()
    return message

def batch_gpt_calls(chunks, build_prompt_func):
    results = []
    temp_batch = []
    for chunk in chunks:
        candidate_batch = temp_batch + [chunk]
        prompt = build_prompt_func(candidate_batch)
        if count_tokens(prompt) > MAX_TOKENS:
            if not temp_batch:
                res = call_gpt(prompt)
                try:
                    results.append(json.loads(res))
                except:
                    results.append(res)
                temp_batch = []
            else:
                prompt = build_prompt_func(temp_batch)
                res = call_gpt(prompt)
                try:
                    results.append(json.loads(res))
                except:
                    results.append(res)
                temp_batch = [chunk]
        else:
            temp_batch = candidate_batch
    if temp_batch:
        prompt = build_prompt_func(temp_batch)
        res = call_gpt(prompt)
        try:
            results.append(json.loads(res))
        except:
            results.append(res)
    combined = []
    for r in results:
        if isinstance(r, list):
            combined.extend(r)
        elif isinstance(r, dict):
            combined.append(r)
        else:
            combined.append(r)
    return combined

def extract_text_from_bytes(resume_bytes, resume_ext):
    if resume_ext.lower() == ".pdf":
        reader = PdfReader(BytesIO(resume_bytes))
        text = ""
        for page in reader.pages:
            text += page.extract_text() + "\n"
        return text.strip()
    if resume_ext.lower() in [".docx", ".doc"]:
        doc = Document(BytesIO(resume_bytes))
        return "\n".join(p.text for p in doc.paragraphs)
    return resume_bytes.decode(errors="ignore")

def build_prompt_for_summaries(resume_text):
    return f"""
Extract from the following resume text a JSON array of job assignments with fields: "jobTitle", "company", "startDate", "endDate", "location", "summary".

Return only JSON array.

Resume:
\"\"\"{resume_text}\"\"\"
"""

def build_prompt_for_details(assignments, resume_text):
    assignments_json = json.dumps(assignments, indent=2)
    return f"""
Given these assignment summaries:
{assignments_json}

And this full resume text:
\"\"\"{resume_text}\"\"\"

For each assignment, extract detailed responsibilities as a list and environment description.

Return a JSON array matching the assignments with added "responsibilities" (array of strings) and "environment" (string).
"""

def extract_assignment_summaries(resume_text):
    prompt = build_prompt_for_summaries(resume_text)
    res = call_gpt(prompt)
    try:
        summaries = json.loads(res)
        if not isinstance(summaries, list):
            return []
        return summaries
    except:
        return []

def extract_assignment_details_batched(assignments, resume_text):
    def prompt_builder(batch):
        return build_prompt_for_details(batch, resume_text)
    return batch_gpt_calls(assignments, prompt_builder)

def detect_field_type(field, template_text):
    pattern = re.compile(rf"{{{{\s*{field}\s*}}}}")
    matches = pattern.findall(template_text)
    if any("for" in m for m in matches):
        return "structured_list"
    return "scalar"

def extract_combined_fields(scalar_fields, resume_text):
    context = {}
    for field, field_type in scalar_fields:
        prompt = f"Extract the value for the field '{field}' from this resume:\n\"\"\"\n{resume_text}\n\"\"\".\nReturn the value as plain text only."
        res = call_gpt(prompt)
        context[field] = res.strip()
    return context

def clean_extra_blank_paragraphs(doc, max_blank=2):
    blank_count = 0
    for p in list(doc.paragraphs):
        if not p.text.strip():
            blank_count += 1
            if blank_count > max_blank:
                p._element.getparent().remove(p._element)
        else:
            blank_count = 0

def process_resume(resume_bytes, template_bytes, output_path, resume_ext):
    resume_text = extract_text_from_bytes(resume_bytes, resume_ext)
    resume_text = re.sub(r'\n{2,}', '\n', resume_text)
    template_doc = Document(BytesIO(template_bytes))
    template_text = "\n".join(p.text for p in template_doc.paragraphs)
    placeholders = DocxTemplate(BytesIO(template_bytes)).get_undeclared_template_variables()
    scalar_fields = []
    structured_fields = []
    for field in placeholders:
        t = detect_field_type(field, template_text)
        if t == "structured_list":
            structured_fields.append(field)
        else:
            scalar_fields.append((field, t))
    context = extract_combined_fields(scalar_fields, resume_text)
    for field, t in scalar_fields:
        if field not in context:
            context[field] = "" if t == "scalar" else []
    for field in structured_fields:
        assignments = extract_assignment_summaries(resume_text)
        context[field] = []
        if assignments:
            details = extract_assignment_details_batched(assignments, resume_text)
            if details:
                context[field].extend(details)
    doc = DocxTemplate(BytesIO(template_bytes))
    doc.render(context)
    temp_buffer = BytesIO()
    doc.save(temp_buffer)
    temp_buffer.seek(0)
    doc_final = Document(temp_buffer)
    clean_extra_blank_paragraphs(doc_final, 2)
    doc_final.save(output_path)


# -------------------------------
# Entry Point
# -------------------------------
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