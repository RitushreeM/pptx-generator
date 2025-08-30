from flask import Flask, request, render_template, send_file, jsonify
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_THEME_COLOR
import io
import os
import json
import logging
import base64

import openai
from openai import OpenAI

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate-pptx', methods=['POST'])
def generate_pptx():
    if 'inputText' not in request.form or \
       'llmApiKey' not in request.form or \
       'pptxTemplate' not in request.files:
        logging.error("Missing required form data.")
        return jsonify({"error": "Missing required form fields"}), 400
    
    input_text = request.form['inputText']
    guidance = request.form.get('guidance', '')
    llm_api_key = request.form['llmApiKey']
    pptx_template = request.files['pptxTemplate']

    if not input_text.strip():
        logging.error("Empty input text provided.")
        return jsonify({"error": "Input text cannot be empty."}), 400
    
    if not llm_api_key.strip():
        logging.error("Empty LLM API key provided.")
        return jsonify({"error": "LLM API key cannot be empty."}), 400
    
    if pptx_template.filename == '':
        logging.error("No pptx template selected.")
        return jsonify({"error": "No PowerPoint template selected."}), 400
    
    try:
        logging.info("Calling LLM for content generation...")
        llm_client = OpenAI(api_key=llm_api_key)

        system_prompt = (
            "You are an expert presentation designer. Your task is to transform raw text into structured slide content for a Powerpoint presentation. Break down the text into logical slides, each with a clear title and concise content. Focus on key points suitable for a presentation. Return the output as a JSON array of side objects. Each slide object MUST have a 'title' (String) and 'content' (array of strings for bullet points or paragraphs). Choose a reasonable number of sildes based on the input text. If the user provides guidance, incorporate it into the slide structure and tone."
        )
        if guidance:
            system_prompt += f"The presentation should be structured in the following manner: {guidance}."

        user_prompt = f"Here is the text to be converted into a presentation: \n\n---\n{input_text}\n---"

        llm_response = llm_client.chat.completions.create(
            model="gpt-3.5-turbo", response_format={"type": "json_object"}, messages=[{"role": "system", "content": system_prompt}, {"role": "user", "content": user_prompt}
            ]
        )
        logging.info("LLM call successful.")

        try:
            llm_output_str = llm_response.choices[0].message.content
            llm_output = json.loads(llm_output_str)
            slides_data = llm_output.get('slides', [])
            if not slides_data:
                raise ValueError("LLM did not return any slides.")
            logging.info(f"LLM generated {len(slides_data)} slides.")
        
        except json.JSONDecodeError as e:
            logging.error(f"Failed to decode LLM response JSON: {e}")
            logging.error(f"LLM raw response: {llm_output_str}")
            return jsonify({"error": "LLM returned invalid JSON. Please try again or refine your guidance."}), 500
        
        except ValueError as e:
            logging.error(f"Error processing LLM response: {e}")
            return jsonify({"error": str(e)}), 500
        
        template_prs = Presentation(pptx_template)
        new_prs = Presentation(pptx_template)

        def get_slide_layout(prs, *possible_names):
            for name in possible_names:
                for layout in prs.slide_layouts:
                    if name.lower() in layout.name.lower():
                        return layout
                    
            logging.warning(f"Could not find any of '{', '.join(possible_names)}' layouts. Using first available layout.")
            return prs.slide_layouts[0]
        
        title_slide_layout = get_slide_layout(template_prs, 'Title Slide', 'Title')
        content_slide_layout = get_slide_layout(template_prs, 'Title and Content', 'Content', 'Text')

        for i, slide_data in enumerate(slides_data):
            title = slides_data.get('title', f'Untitled Slide {i+1}')
            content_lines = slides_data.get('content', [])

            current_layout = title_slide_layout if i == 0 else content_slide_layout
            slide = new_prs.slides.add_slide(current_layout)

            title_shape = None
            for shape in slide.shapes:
                if shape.is_placeholder and shape.placeholder_format.idx == 0:
                    title_shape = shape
                    break
            if title_shape:
                title_shape.text = title
                
            else:
                logging.warning(f"No title placeholder found for slide {i+1}. Adding generic textbox for title.")
                left = Inches(0.5)
                top = Inches(0.5)
                width = Inches(9)
                height = Inches(1)
                title_textbox = slide.shapes.add_textbox(left, top, width, height)
                title_textbox.text_frame.paragraphs[0].text = title

            body_shape = None
            for shape in slide.shapes:
                if shape.has_text_frame and shape.is_placeholder and shape.placeholder_format.idx is not None and shape.placeholder_format.idx in [1, 2]:
                    body_shape = shape
                    break

            if content_lines and body_shape:
                text_frame = body_shape.text_frame
                text_frame.clear()

                for line in content_lines:
                    p = text_frame.add_paragraph()
                    p.text = line
                    p.level = 0

            elif content_lines and not body_shape:
                logging.warning(f"Could not find suitable body placeholder for slide {i+1}: '{title}'. Adding content as generic textbox")

                left = Inches(0.5)
                top = Inches(2)
                width = Inches(9)
                height = Inches(5)
                content_textbox = slide.shapes.add_textbox(left, top, width, height)
                text_frame = content_textbox.text_frame
                for line in content_lines:
                    p = text_frame.add_paragraph()
                    p.text = line
                    p.level = 0
        
        output_buffer = io.BytesIO()
        new_prs.save(output_buffer)
        output_buffer.seek(0)

        logging.info("Presentation generated successfully.")
        return send_file(output_buffer, mimetype='application/vnd.openxmlformats-officiedocument.presentationml.presentation', as_attachment=True, download_name='generated_presentation.pptx')
    except openai.APIError as e:
        logging.error(f"LLM API Error: {e.status_code} - {e.response}")
        return jsonify({"error": f"LLM API Error: {e.status_code} - {e.response.json().get('message', 'Unknown error')}"}), 500
    
    except Exception as e:
        logging.exception("An unexpected error occurred during PPTX generation.")
        return jsonify({"error": f"An internal server error occurred: {str(e)}"}), 500
    
if __name__ == '__main__':
    app.run(debug=True, port=5000)
            