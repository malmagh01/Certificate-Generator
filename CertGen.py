from flask import Flask, request, jsonify
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_VERTICAL_ANCHOR
from pptx.dml.color import RGBColor
import os
import subprocess
import tempfile

# Constants
TEMPLATE_PATH = "/Users/maryamalmaghrabi/Documents/activity-recorder/backend/CertificateGenerator/templates/AssemWorkshop(1).pptx"
OUTPUT_DIR = "/Users/maryamalmaghrabi/Documents/activity-recorder/backend/CertificateGenerator/certificates"
FONT_NAME = "Georgia"
FONT_SIZE = 30
TEXT_COLOR = RGBColor(0, 0, 0)  # black
HOST = "0.0.0.0"
PORT = 5002

app = Flask(__name__)

def create_certificate(full_name, certificate_id, template_path, output_dir, font_name):
    """Generate a PDF certificate with the full_name and certificate_id on it."""
    try:
        # Validate template path
        if not os.path.exists(template_path):
            raise Exception(f"Template file not found at: {template_path}")
        
        # Validate output directory permissions
        os.makedirs(output_dir, exist_ok=True)
        if not os.access(output_dir, os.W_OK):
            raise Exception(f"No write permission for output directory: {output_dir}")

        safe_name = "".join(c for c in full_name if c.isalnum() or c == " ")
        output_filename = f"certificate_{safe_name.replace(' ', '_')}_{certificate_id}.pdf"
        temp_pptx = os.path.join(tempfile.gettempdir(), f"temp_{safe_name.replace(' ', '_')}_{certificate_id}.pptx")
        output_path = os.path.join(output_dir, output_filename)

        # Load template
        prs = Presentation(template_path)

        # Check all slides for name and certificate ID
        name_replaced = False
        id_replaced = False
        for slide in prs.slides:
            # print(f"Debug: Checking slide {prs.slides.index(slide)}")
            for shape in slide.shapes:
                if shape.has_text_frame:
                    # Check entire shape text, stripping whitespace
                    shape_text = shape.text.strip().lower()
                    # print(f"Debug: Shape {shape.name} text: '{shape.text}'")
                    
                    # Replace name
                    if "name" in shape_text:
                        # print(f"Debug: Found 'name' in shape {shape.name}, replacing with '{full_name}'")
                        text_frame = shape.text_frame
                        text_frame.clear()  # Clear existing text
                        p = text_frame.paragraphs[0]
                        run = p.add_run()
                        run.text = full_name
                        run.font.name = font_name
                        run.font.size = Pt(FONT_SIZE)
                        run.font.color.rgb = TEXT_COLOR
                        p.alignment = PP_ALIGN.CENTER
                        text_frame.vertical_anchor = MSO_VERTICAL_ANCHOR.MIDDLE
                        name_replaced = True
                    
                    # Replace certificate ID
                    elif "certificate id: idnumber" in shape_text.lower():
                        # print(f"Debug: Found 'certificate id: idnumber' in shape {shape.name}, replacing with 'Certificate ID: {certificate_id}'")
                        text_frame = shape.text_frame
                        for paragraph in text_frame.paragraphs:
                            for run in paragraph.runs:
                                if "idnumber" in run.text.lower():
                                    run.text = run.text.replace("idnumber", certificate_id)
                                    id_replaced = True
                                    break
                            if id_replaced:
                                break

            # Stop after both replacements are done
            if name_replaced and id_replaced:
                break

        if not name_replaced:
            raise Exception("No placeholder text 'NAME' found in the template.")
        if not id_replaced:
            raise Exception("No placeholder text 'Certificate ID: idnumber' found in the template.")
        
        # Save temporary PPTX
        prs.save(temp_pptx)
        # print(f"Temporary PPTX saved to: {temp_pptx}")

        # Convert PPTX to PDF using LibreOffice
        try:
            subprocess.run([
                "soffice", 
                "--headless", 
                "--convert-to", 
                "pdf", 
                temp_pptx, 
                "--outdir", 
                output_dir
            ], check=True)
            # print(f"PDF saved to: {output_path}")
        except subprocess.CalledProcessError as e:
            raise Exception(f"PDF conversion failed: {str(e)}")
        finally:
            # Clean up temporary PPTX
            if os.path.exists(temp_pptx):
                os.remove(temp_pptx)
                # print(f"Temporary PPTX removed: {temp_pptx}")

        return output_filename
    except Exception as e:
        raise Exception(f"Certificate generation error: {str(e)}")

@app.route("/")
def certificates_page():
    return "This is the certificates page"

@app.route("/generate-certificate", methods=["POST"])
def generate_certificate():
    data = request.get_json()
    full_name = data.get("full_name")
    certificate_id = data.get("certificate_id")
    if not full_name or not certificate_id:
        return jsonify({"status": "error", "message": "full_name and certificate_id required"}), 400

    try:
        output_filename = create_certificate(full_name, certificate_id, TEMPLATE_PATH, OUTPUT_DIR, FONT_NAME)
        certificate_url = f"/certificates/{output_filename}"
        return jsonify({"status": "success", "certificate_url": certificate_url})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == "__main__":
    app.run(debug=True, host=HOST, port=PORT)