import os
import io
import json
import requests
from fastapi import FastAPI, File, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from fastapi.requests import Request
from openpyxl import Workbook
from google.cloud import vision

app = FastAPI()
templates = Jinja2Templates(directory="templates")

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

HEADERS = [
    "Vendor GSTIN","Vendor Address","Customer GSTIN","Customer Address",
    "Invoice Number","Invoice Date","Description of Goods","HSN",
    "Taxable Value","Tax - IGST","Tax - CGST","Tax - SGST",
    "Place of Supply","Place of Supply (IGST)"
]

def extract_text_with_vision(file_bytes):
    client = vision.ImageAnnotatorClient.from_service_account_file("google-credentials.json")
    image = vision.Image(content=file_bytes)
    response = client.text_detection(image=image)
    texts = response.text_annotations
    if texts:
        return texts[0].description
    return ""

def extract_fields_from_text(text):
    prompt = f"""
You are an expert at reading Indian GST invoices.

Extract the following fields and return ONLY valid JSON.

Fields:
{HEADERS}

Rules:
- If value not found write "NA"
- No explanation
- Only raw JSON
"""

    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={GEMINI_API_KEY}"

    response = requests.post(
        url,
        headers={"Content-Type": "application/json"},
        json={
            "contents":[{"parts":[{"text":text},{"text":prompt}]}],
            "generationConfig":{"temperature":0}
        }
    )

    result = response.json()
    raw = result["candidates"][0]["content"]["parts"][0]["text"]

    raw = raw.replace("```json","").replace("```","").strip()
    first = raw.find("{")
    last = raw.rfind("}")
    raw = raw[first:last+1]

    return json.loads(raw)

def validate_data(data):
    status = "Valid"
    remarks = ""

    if data["Tax - IGST"] != "NA":
        if data["Tax - CGST"] != "NA" or data["Tax - SGST"] != "NA":
            status = "Error"
            remarks = "IGST present but CGST/SGST also present"

    return status, remarks

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/process")
async def process(files: list[UploadFile] = File(...)):

    wb = Workbook()
    ws = wb.active

    ws.append(HEADERS + ["Validation Status","Remarks"])

    for file in files:
        content = await file.read()

        if file.filename.endswith(".json"):
            data = json.loads(content.decode())
        else:
            text = extract_text_with_vision(content)
            data = extract_fields_from_text(text)

        status, remarks = validate_data(data)

        row = [data.get(h,"NA") for h in HEADERS]
        ws.append(row + [status, remarks])

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition":"attachment; filename=invoice_output.xlsx"}
    )