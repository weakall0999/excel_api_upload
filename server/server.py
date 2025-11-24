from fastapi import FastAPI, File, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
import httpx
import os
from dotenv import load_dotenv

load_dotenv()
EDGE_FUNCTION_URL = os.getenv("EDGE_FUNCTION_URL")
EDGE_SECRET = os.getenv("EDGE_SECRET")

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # adjust if you want to restrict
    allow_methods=["POST"],
    allow_headers=["*"],
)

@app.post("/upload_excel")
async def upload_excel(file: UploadFile = File(...)):
    if not file.filename.endswith((".xlsx",".xls")):
        return JSONResponse(status_code=400, content={"error":"Only Excel files allowed"})
    content = await file.read()
    headers = {"x-edge-secret": EDGE_SECRET, "Content-Type":"application/octet-stream"}
    try:
        async with httpx.AsyncClient(timeout=None) as client:
            resp = await client.post(EDGE_FUNCTION_URL, headers=headers, content=content)
        return JSONResponse(content=resp.json())
    except Exception as e:
        return JSONResponse(status_code=500, content={"error":str(e)})
