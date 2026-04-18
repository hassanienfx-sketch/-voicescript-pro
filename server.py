"""
VoiceScript Pro — Backend Server
يشغّل Whisper محلياً، يترجم النص، ويُصدّر SRT و DOCX

تثبيت المتطلبات:
    pip install fastapi uvicorn python-multipart openai-whisper deep-translator python-docx

تشغيل السيرفر:
    python server.py
    أو
    uvicorn server:app --host 0.0.0.0 --port 8000 --reload
"""

import os
import io
import json
import time
import tempfile
from pathlib import Path
from datetime import timedelta
from typing import Optional

import uvicorn
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse

# Whisper
import whisper

# Translation
from deep_translator import GoogleTranslator

# DOCX
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ─────────────────────────────────────────
# App Setup
# ─────────────────────────────────────────
app = FastAPI(title="VoiceScript Pro API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],       # في الإنتاج: ضع domain الواجهة هنا
    allow_methods=["*"],
    allow_headers=["*"],
)

# Model cache — يُحمَّل مرة واحدة ويُعاد استخدامه
_whisper_model: Optional[whisper.Whisper] = None

LANG_MAP = {
    "ar":    "Arabic",
    "en":    "English",
    "fr":    "French",
    "de":    "German",
    "es":    "Spanish",
    "tr":    "Turkish",
    "zh":    "Chinese",
    "auto":  "Auto-detect",
}

OUTPUT_DIR = Path("outputs")
OUTPUT_DIR.mkdir(exist_ok=True)


# ─────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────

def load_model(model_size: str = "medium") -> whisper.Whisper:
    """تحميل نموذج Whisper مع cache."""
    global _whisper_model
    if _whisper_model is None:
        print(f"[Whisper] Loading model: {model_size} ...")
        _whisper_model = whisper.load_model(model_size)
        print("[Whisper] Model loaded ✓")
    return _whisper_model


def seconds_to_srt_time(seconds: float) -> str:
    """تحويل ثواني إلى صيغة SRT  HH:MM:SS,mmm"""
    ms = int((seconds % 1) * 1000)
    s = int(seconds)
    h = s // 3600
    m = (s % 3600) // 60
    s = s % 60
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def build_srt(segments: list) -> str:
    """بناء نص SRT من segments الـ Whisper."""
    lines = []
    for i, seg in enumerate(segments, 1):
        start = seconds_to_srt_time(seg["start"])
        end   = seconds_to_srt_time(seg["end"])
        text  = seg["text"].strip()
        lines.append(f"{i}\n{start} --> {end}\n{text}\n")
    return "\n".join(lines)


def translate_text(text: str, source_lang: str, target_lang: str) -> str:
    """ترجمة نص باستخدام GoogleTranslator (مجاني، بدون API key)."""
    if source_lang == target_lang or target_lang == "none":
        return text

    # deep_translator يستخدم رموز ISO 639-1
    src = "auto" if source_lang == "auto" else source_lang
    try:
        # نقسّم النص لأجزاء ≤4000 حرف (حد Google المجاني)
        chunks = [text[i:i+4000] for i in range(0, len(text), 4000)]
        translated_chunks = []
        for chunk in chunks:
            t = GoogleTranslator(source=src, target=target_lang).translate(chunk)
            translated_chunks.append(t or chunk)
        return " ".join(translated_chunks)
    except Exception as e:
        print(f"[Translation] Error: {e}")
        return text   # fallback: نُعيد النص الأصلي


def build_docx(
    original_text: str,
    translated_text: str,
    srt_content: str,
    source_lang: str,
    target_lang: str,
    filename: str,
) -> bytes:
    """إنشاء ملف DOCX منسّق يحتوي النص الأصلي والمترجم و SRT."""
    doc = Document()

    # ── Page margins ──
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1.2)
        section.right_margin  = Inches(1.2)

    # ── Title ──
    title = doc.add_heading("VoiceScript Pro — تقرير النسخ", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.color.rgb = RGBColor(0x7C, 0x3A, 0xED)

    # ── Metadata ──
    meta = doc.add_paragraph()
    meta.add_run(f"الملف: {filename}  |  اللغة المصدر: {LANG_MAP.get(source_lang, source_lang)}  |  "
                 f"اللغة الهدف: {LANG_MAP.get(target_lang, target_lang)}\n"
                 f"تاريخ المعالجة: {time.strftime('%Y-%m-%d %H:%M:%S')}")
    meta.runs[0].font.size = Pt(9)
    meta.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x99)
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()  # فراغ

    # ── Original Text ──
    h1 = doc.add_heading("النص الأصلي", level=1)
    h1.runs[0].font.color.rgb = RGBColor(0x06, 0xB6, 0xD4)

    para_orig = doc.add_paragraph(original_text)
    para_orig.paragraph_format.space_after = Pt(12)

    doc.add_paragraph()

    # ── Translated Text ──
    if translated_text and translated_text != original_text:
        h2 = doc.add_heading("النص المترجم", level=1)
        h2.runs[0].font.color.rgb = RGBColor(0x06, 0xB6, 0xD4)

        para_trans = doc.add_paragraph(translated_text)
        para_trans.paragraph_format.space_after = Pt(12)

        doc.add_paragraph()

    # ── SRT ──
    h3 = doc.add_heading("ملف الترجمة (SRT)", level=1)
    h3.runs[0].font.color.rgb = RGBColor(0x06, 0xB6, 0xD4)

    srt_para = doc.add_paragraph(srt_content)
    srt_para.runs[0].font.name = "Courier New"
    srt_para.runs[0].font.size = Pt(9)

    # ── حفظ في الذاكرة ──
    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


# ─────────────────────────────────────────
# Routes
# ─────────────────────────────────────────

@app.get("/")
def root():
    return {"status": "ok", "message": "VoiceScript Pro API is running 🚀"}


@app.get("/health")
def health():
    return {"status": "healthy", "model_loaded": _whisper_model is not None}


@app.post("/transcribe")
async def transcribe(
    file:          UploadFile = File(...),
    model_size:    str = Form("medium"),      # tiny | base | small | medium | large
    source_lang:   str = Form("auto"),        # auto أو رمز ISO مثل ar, en
    target_lang:   str = Form("en"),          # رمز ISO أو none
    enable_translate: str = Form("true"),
    speaker_labels:   str = Form("false"),
):
    t0 = time.time()

    # ── التحقق من نوع الملف ──
    allowed = {".mp3", ".wav", ".m4a", ".mp4", ".ogg", ".flac", ".webm", ".mkv", ".avi"}
    ext = Path(file.filename).suffix.lower()
    if ext not in allowed:
        raise HTTPException(status_code=400, detail=f"نوع الملف غير مدعوم: {ext}")

    # ── حفظ الملف مؤقتاً ──
    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        content = await file.read()
        tmp.write(content)
        tmp_path = tmp.name

    try:
        # ── تحميل نموذج Whisper ──
        model = load_model(model_size)

        # ── النسخ ──
        lang_arg = None if source_lang == "auto" else source_lang
        result = model.transcribe(
            tmp_path,
            language=lang_arg,
            verbose=False,
            word_timestamps=False,
        )

        original_text    = result["text"].strip()
        detected_lang    = result.get("language", source_lang)
        segments         = result.get("segments", [])

        # ── بناء SRT ──
        srt_content = build_srt(segments)

        # ── الترجمة ──
        do_translate = enable_translate.lower() == "true"
        translated_text = ""
        if do_translate and target_lang and target_lang != "none" and target_lang != detected_lang:
            translated_text = translate_text(original_text, detected_lang, target_lang)
        else:
            translated_text = original_text

        # ── إنشاء DOCX ──
        docx_bytes = build_docx(
            original_text=original_text,
            translated_text=translated_text,
            srt_content=srt_content,
            source_lang=detected_lang,
            target_lang=target_lang,
            filename=file.filename,
        )

        # ── حفظ الملفات للتحميل ──
        safe_name = Path(file.filename).stem.replace(" ", "_")
        srt_path  = OUTPUT_DIR / f"{safe_name}.srt"
        docx_path = OUTPUT_DIR / f"{safe_name}.docx"

        srt_path.write_text(srt_content, encoding="utf-8")
        docx_path.write_bytes(docx_bytes)

        elapsed = round(time.time() - t0, 2)
        word_count = len(original_text.split())
        char_count = len(original_text)

        return JSONResponse({
            "status":           "success",
            "original":         original_text,
            "translated":       translated_text,
            "srt":              srt_content,
            "detected_lang":    detected_lang,
            "word_count":       word_count,
            "char_count":       char_count,
            "segment_count":    len(segments),
            "elapsed_seconds":  elapsed,
            "srt_filename":     srt_path.name,
            "docx_filename":    docx_path.name,
        })

    finally:
        os.unlink(tmp_path)   # حذف الملف المؤقت


@app.get("/download/{filename}")
def download_file(filename: str):
    """تحميل SRT أو DOCX."""
    path = OUTPUT_DIR / filename
    if not path.exists():
        raise HTTPException(status_code=404, detail="الملف غير موجود")

    media_types = {
        ".srt":  "text/plain; charset=utf-8",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".txt":  "text/plain; charset=utf-8",
    }
    mt = media_types.get(path.suffix, "application/octet-stream")
    return FileResponse(path=str(path), media_type=mt, filename=filename)


# ─────────────────────────────────────────
# Entry Point
# ─────────────────────────────────────────
if __name__ == "__main__":
    uvicorn.run("server:app", host="0.0.0.0", port=8000, reload=True)
