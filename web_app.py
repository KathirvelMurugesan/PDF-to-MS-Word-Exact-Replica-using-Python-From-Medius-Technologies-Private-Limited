from flask import Flask, send_file
from app import create_doc_from_pdf

app = Flask(__name__)

@app.route("/")
def generate():
    create_doc_from_pdf(
        "input/django_assignment.pdf",
        "output/output.docx"
    )
    return send_file(
        "output/output.docx",
        as_attachment=True
    )

if __name__ == "__main__":
    app.run(debug=True)
