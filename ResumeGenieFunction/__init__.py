import logging
import azure.functions as func
import os
import tempfile
import base64
import resume_genie_core

def generate_template_mode(body):
    input_b64 = body.get("template_base64")
    if not input_b64:
        return func.HttpResponse("Missing 'template_base64'", status_code=400)

    input_bytes = base64.b64decode(input_b64)    
    output_path = os.path.join(tempfile.gettempdir(), "generated_template.docx")

    try:
        resume_genie_core.process_resume_to_jinja(input_bytes, output_path)
    except Exception as e:
        return func.HttpResponse(f"Template generation failed: {e}", status_code=500)

    with open(output_path, "rb") as f:
        output_b64 = base64.b64encode(f.read()).decode("utf-8")

    return func.HttpResponse(output_b64, status_code=200, mimetype="text/plain")

def generate_resume_mode(body, template_type):
    resume_ext = body.get('resume_ext', '.docx')
    resume_b64 = body.get('resume_base64')
    template_b64 = body.get('template_base64')
    if not resume_b64 or not template_b64:
        logging.error("Missing 'resume_base64' or 'template_base64' in request body.")
        return func.HttpResponse("Missing 'resume_base64' or 'template_base64'", status_code=400)

    # Decode both documents
    resume_bytes = base64.b64decode(resume_b64)
    template_bytes = base64.b64decode(template_b64)

    # Determine file types (optional: assume .docx)
    template_ext = ".docx"

    # Output path (only thing written to disk)
    output_path = os.path.join(tempfile.gettempdir(), "generated_resume.docx")

    logging.debug("Calling process_resume...")
    resume_genie_core.process_resume(resume_bytes, template_bytes, output_path, resume_ext, template_type)        
    with open(output_path, "rb") as result:
            doc_bytes = result.read()
            doc_base64 = base64.b64encode(doc_bytes).decode("utf-8")

    logging.debug("Resume generated and encoded successfully.")
    return func.HttpResponse(
            body=doc_base64,
            status_code=200,
            mimetype="text/plain"  # or "application/octet-stream"
        )


def main(req: func.HttpRequest) -> func.HttpResponse:
    logging.debug("ResumeGenie triggered.")

    try:
        body = req.get_json()
        print("Received body:", body)  # Debug line
        mode = body.get('mode', 'resume')
        # fetch template type
        template_type = body.get('resume_Template')
        try:
            template_type = body.get('resume_Template', "")
            if not template_type or template_type.strip() == "":
                template_type = "agreeya resume template"
                logging.info("No template_type provided; defaulting to 'agreeya resume template'")
            else:
                template_type = template_type.strip().lower()
        except Exception as e:
            logging.error(f"Error reading template_type: {e}")
            template_type = "agreeya resume template"
            logging.info("Fallback: Using 'agreeya resume template'")   
        if mode == 'template':
            return generate_template_mode(body)
        else:
            return generate_resume_mode(body, template_type)
       
    except Exception as e:
        logging.error(f"Failed to process resume: {e}")
        return func.HttpResponse(f"Error: {e}", status_code=500)
    

    

    
    

