from flask import Flask, request, render_template, send_file
import google.generativeai as genai
import os
from dotenv import load_dotenv
from docx import Document 
from docx.shared import Pt 
import re 

# Load environment variables from .env file
load_dotenv()

# Fetch API key securely from environment variables
api_key = os.getenv("API_KEY")  # Change this to match your .env file
genai.configure(api_key=api_key)

app = Flask(__name__)

@app.route('/', methods=['GET', 'POST'])
def generate_doc():
    if request.method == 'POST':
        return generate()
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    # Fetch data from the form
    desired_title = request.form['desired_title']
    description = request.form['description']
    date = request.form['date']
    signatory = request.form['signatory']

    # Print the received data for debugging
    print("Received Desired Title:", desired_title)
    print("Received Description:", description)
    print("Received Date:", date)
    print("Received Signatory:", signatory)

    # Generate the title and content using AI
    title, content = generate_ai_content(desired_title, description)

    # Print the generated title and content
    print("Generated Title:", title)
    print("Generated Content:", content)

    # Load the template document
    doc = Document("Template1.docx")

    # Replace placeholders in the main document body
    for paragraph in doc.paragraphs:
        if '{title}' in paragraph.text:
            paragraph.text = paragraph.text.replace('{title}', title)
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(15)

        if '{content}' in paragraph.text:
            paragraph.text = paragraph.text.replace('{content}', content)
            for run in paragraph.runs:
                run.font.size = Pt(15)

        if '{date}' in paragraph.text:
            paragraph.text = paragraph.text.replace('{date}', date)
            for run in paragraph.runs:
                run.font.size = Pt(15)

        if '{signatory}' in paragraph.text:
            paragraph.text = paragraph.text.replace('{signatory}', signatory)
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(15)

    # Access the footer and replace the {signatory} placeholder
    for section in doc.sections:
        footer = section.footer
        for paragraph in footer.paragraphs:
            if '{signatory}' in paragraph.text:
                paragraph.text = paragraph.text.replace('{signatory}', signatory)
                for run in paragraph.runs:
                    run.bold = True
                    run.font.size = Pt(15)

    # Save the generated document
    doc_path = "generated_document.docx"
    doc.save(doc_path)

    return send_file(doc_path, as_attachment=True)

def generate_ai_content(desired_title, description):
    model = genai.GenerativeModel("gemini-1.5-flash")
    response = model.generate_content(f"Generate a title similar to '{desired_title}' and content based on the description: {description}.")
    
    # Print response object for debugging
    print("Response Object:", response)

    # Extract content from response
    content = response.text  # Assuming the response contains a 'text' attribute for generated content
    title = content.splitlines()[0] 
    content = '\n'.join(content.splitlines()[1:]) 

    # Clean up unwanted characters like hashtags, asterisks, etc.
    title = re.sub(r'[#*]+', '', title).strip()
    content = content.replace('*', '').replace('**', '')  # Clean content

    return title, content

if __name__ == '__main__':
    app.run(debug=True)
