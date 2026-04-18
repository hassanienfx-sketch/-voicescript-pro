# 🎙 VoiceScript Pro

تفريغ الصوت إلى نص محلياً باستخدام **Whisper** مع ترجمة وتصدير SRT + DOCX.

---

## 🚀 تشغيل المشروع

### 1. تثبيت المتطلبات

```bash
pip install -r requirements.txt
```

> **ملاحظة:** لتشغيل Whisper تحتاج إلى `ffmpeg`:
> - **macOS:** `brew install ffmpeg`
> - **Ubuntu:** `sudo apt install ffmpeg`
> - **Windows:** [تحميل ffmpeg](https://ffmpeg.org/download.html)

---

### 2. تشغيل السيرفر

```bash
python server.py
```

أو بـ reload تلقائي عند تعديل الكود:

```bash
uvicorn server:app --host 0.0.0.0 --port 8000 --reload
```

السيرفر يعمل على: `http://localhost:8000`

---

### 3. فتح الواجهة

افتح `audio_transcriber.html` في المتصفح مباشرةً (double-click).

---

## 📁 هيكل الملفات

```
voicescript-pro/
├── server.py               ← FastAPI backend
├── audio_transcriber.html  ← الواجهة
├── requirements.txt
├── outputs/                ← الملفات المُنتجة (SRT, DOCX)
└── README.md
```

---

## ⚙️ نماذج Whisper

| النموذج | الحجم | الدقة | السرعة |
|---------|-------|-------|--------|
| tiny    | 39 MB | ★★☆☆☆ | سريع جداً |
| base    | 74 MB | ★★★☆☆ | سريع |
| small   | 244 MB| ★★★★☆ | متوسط |
| medium  | 769 MB| ★★★★☆ | مناسب ✓ |
| large   | 1.5 GB| ★★★★★ | بطيء |

---

## 🔌 API Endpoints

| Endpoint | الوصف |
|----------|-------|
| `GET /` | حالة السيرفر |
| `GET /health` | فحص الاتصال |
| `POST /transcribe` | رفع الملف ومعالجته |
| `GET /download/{filename}` | تحميل SRT أو DOCX |

---

## 🌐 الترجمة المدعومة

الترجمة تعمل عبر **Google Translate** (مجاناً، بدون API key) باستخدام مكتبة `deep-translator`.

---

## 📝 ملاحظات

- في أول تشغيل سيقوم Whisper بتحميل النموذج (قد يأخذ دقيقة حسب الاتصال)
- النموذج يُحمَّل مرة واحدة ثم يبقى في الذاكرة
- مجلد `outputs/` يُنشأ تلقائياً عند أول تحويل
