import azure.functions as func
import logging
import io
from docx import Document

app = func.FunctionApp(http_auth_level=func.AuthLevel.ANONYMOUS)

@app.route(route="process-doc")
def process_doc(req: func.HttpRequest) -> func.HttpResponse:
    logging.info('Processing Word document...')

    file = req.files.get('file')
    if not file:
        return func.HttpResponse(
            "No file uploaded. Please send a Word document (.docx)",
            status_code=400
        )

    # Read Word file
    try:
        doc = Document(io.BytesIO(file.read()))
        text = "\n".join([para.text for para in doc.paragraphs])
        return func.HttpResponse(
            text,
            mimetype="text/plain",
            status_code=200
        )
    except Exception as e:
        return func.HttpResponse(
            f"Error reading document: {str(e)}",
            status_code=500
        )
