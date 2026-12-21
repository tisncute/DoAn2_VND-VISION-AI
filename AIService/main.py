# -*- coding: utf-8 -*-
"""
Dịch vụ AI (FastAPI) - Hệ thống nhận diện mệnh giá tiền Việt Nam.
Chạy:  .venv\\Scripts\\python -m uvicorn main:app --host 127.0.0.1 --port 8001
Web ASP.NET Core gọi các API này qua HttpClient (http://127.0.0.1:8001).
"""
import asyncio
import base64

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import Response

from currency_model import CLASS_LABELS_VN, CLASSES, CONF_THRESHOLD, IMG_SIZE, CurrencyRecognizer, synthesize_speech_b64

app = FastAPI(title="Hệ thống AI nhận diện mệnh giá tiền Việt Nam hỗ trợ người khiếm thị", version="1.1.0")
recognizer = CurrencyRecognizer()
MAX_BYTES = 10 * 1024 * 1024


@app.on_event("startup")
def _startup() -> None:
    ok = recognizer.load()
    print(f"[AI] Backend={recognizer.backend} Model={recognizer.model_path if ok else recognizer.load_error}")


@app.get("/health")
def health():
    return {
        "status": "ok" if recognizer.ready else "no_model",
        "backend": recognizer.backend,
        "model_loaded": recognizer.ready,
        "model_path": str(recognizer.model_path) if recognizer.model_path else None,
        "gradcam_layer": recognizer.gradcam_layer,
        "message": None if recognizer.ready else recognizer.load_error,
        "classes": CLASSES,
        "labels": CLASS_LABELS_VN,
        "img_size": list(IMG_SIZE),
        "conf_threshold": CONF_THRESHOLD,
    }


@app.post("/reload")
def reload_model():
    ok = recognizer.load()
    return {"model_loaded": ok, "backend": recognizer.backend, "message": None if ok else recognizer.load_error}


@app.post("/predict")
async def predict(
    file: UploadFile = File(...),
    gradcam: bool = Form(True),
    audio: bool = Form(False),
    roi: bool = Form(False),
):
    data = await file.read()
    if not data:
        raise HTTPException(400, "Chưa chọn ảnh.")
    if len(data) > MAX_BYTES:
        raise HTTPException(413, "Ảnh vượt quá 10MB.")
    if not recognizer.ready:
        raise HTTPException(503, recognizer.load_error or "Mô hình chưa sẵn sàng.")
    try:
        return await asyncio.to_thread(recognizer.predict, data, gradcam, audio, roi)
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post("/tts")
def tts(text: str = Form(...)):
    b64 = synthesize_speech_b64(text[:300])
    if not b64:
        raise HTTPException(502, "Không tạo được giọng nói (kiểm tra kết nối Internet).")
    return Response(content=base64.b64decode(b64), media_type="audio/mpeg")
