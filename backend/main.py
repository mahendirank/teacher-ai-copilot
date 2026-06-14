"""
Teacher AI Co-Pilot — backend "brain"
Reads an uploaded chapter (PDF / image / PPT / DOCX / TXT) and answers
the teacher's request using Google Gemini (free tier).

Free-capacity features:
- KEY ROTATION across multiple free Gemini keys (from different Gmail
  accounts) — load-balanced, and on a 429/quota error it instantly fails
  over to the next key, then the next model. All stays on the free tier.
"""
import base64, io, os, mimetypes, threading, subprocess, tempfile, glob
import httpx
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from fastapi.staticfiles import StaticFiles

# --- Keys: comma- or newline-separated. Put keys from DIFFERENT Gmail
#     accounts here to actually multiply your free quota. ---
_raw_keys = os.environ.get("GEMINI_API_KEY", "") + "," + os.environ.get("GEMINI_API_KEYS", "")
KEYS = []
for k in _raw_keys.replace("\n", ",").split(","):
    k = k.strip()
    if k and k not in KEYS:
        KEYS.append(k)

# --- Models tried in order (both confirmed on free tier). ---
MODELS = [m.strip() for m in os.environ.get(
    "GEMINI_MODELS", "gemini-2.5-flash,gemini-flash-latest"
).split(",") if m.strip()]

MAX_BYTES = 18 * 1024 * 1024  # 18 MB upload cap
NATIVE_MIME = {"application/pdf", "image/png", "image/jpeg", "image/jpg", "image/webp", "image/heic"}
OFFICE_EXT = (".ppt", ".pptx", ".doc", ".docx", ".odp", ".odt", ".rtf")


def _office_to_pdf(data: bytes, fname: str):
    """Convert a PowerPoint/Word file to PDF with LibreOffice so Gemini can SEE it."""
    try:
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, os.path.basename(fname) or "in.pptx")
            with open(src, "wb") as f:
                f.write(data)
            subprocess.run(
                ["soffice", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", td, src],
                check=True, timeout=110,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                env={**os.environ, "HOME": "/tmp"},
            )
            pdfs = glob.glob(os.path.join(td, "*.pdf"))
            if pdfs:
                with open(pdfs[0], "rb") as f:
                    return f.read()
    except Exception:
        return None
    return None

# round-robin starting point so load spreads across keys
_rr = {"i": 0}
_lock = threading.Lock()
def _next_start(n):
    if n <= 1:
        return 0
    with _lock:
        v = _rr["i"]
        _rr["i"] = (v + 1) % n
        return v

app = FastAPI(title="Teacher AI Co-Pilot Brain")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://teacherai.zyvoratech.co", "https://mahendirank.github.io", "*"],
    allow_methods=["*"], allow_headers=["*"],
)


@app.get("/api/health")
def health():
    return {"ok": True, "models": MODELS, "keys": len(KEYS)}


def _extract_pptx(data: bytes) -> str:
    from pptx import Presentation
    prs = Presentation(io.BytesIO(data))
    out = []
    for i, slide in enumerate(prs.slides, 1):
        lines = [f"--- Slide {i} ---"]
        for shape in slide.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    t = "".join(r.text for r in p.runs).strip()
                    if t:
                        lines.append(t)
        out.append("\n".join(lines))
    return "\n\n".join(out)


def _extract_docx(data: bytes) -> str:
    import docx
    d = docx.Document(io.BytesIO(data))
    return "\n".join(p.text for p in d.paragraphs if p.text.strip())


async def _generate(parts):
    """Try every (key, model) combo until one succeeds. Free-tier friendly."""
    if not KEYS:
        raise HTTPException(503, "AI key not configured on server.")
    payload = {"contents": [{"parts": parts}],
               "generationConfig": {"temperature": 0.4, "maxOutputTokens": 2600}}
    n = len(KEYS)
    start = _next_start(n)
    order = [KEYS[(start + j) % n] for j in range(n)]
    last = "no response"
    async with httpx.AsyncClient(timeout=120) as client:
        for key in order:
            for model in MODELS:
                url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
                try:
                    r = await client.post(url, params={"key": key}, json=payload)
                except Exception as e:
                    last = f"network: {e}"
                    continue
                if r.status_code == 200:
                    data = r.json()
                    try:
                        text = data["candidates"][0]["content"]["parts"][0]["text"]
                        return text.strip(), model
                    except Exception:
                        last = "empty answer (try rephrasing or a smaller file)"
                        continue
                if r.status_code == 429:          # this key/model is rate-limited → next
                    last = "rate-limited"
                    continue
                if r.status_code in (400, 401, 403):  # bad/invalid key → skip to next key
                    last = f"key rejected ({r.status_code})"
                    break
                last = f"AI error {r.status_code}"
    raise HTTPException(503, f"All free keys are busy right now ({last}). Wait a few seconds and try again, "
                             f"or use the ‘Open in ChatGPT’ button below.")


@app.post("/api/ask")
async def ask(
    question: str = Form(...),
    lang: str = Form("English"),
    file: UploadFile | None = File(None),
):
    system = ("You are a helpful, experienced State Board (Samacheer Kalvi) school teacher's assistant. "
              "Give clear, classroom-ready answers in simple language. "
              f"Reply in {lang}. ")
    parts = [{"text": system + "\n\nTEACHER'S REQUEST:\n" + question}]

    if file is not None:
        data = await file.read()
        if len(data) > MAX_BYTES:
            raise HTTPException(413, "File too large. Please upload under 18 MB.")
        mime = file.content_type or mimetypes.guess_type(file.filename or "")[0] or ""
        fname = (file.filename or "").lower()
        if mime in NATIVE_MIME or fname.endswith((".pdf", ".png", ".jpg", ".jpeg", ".webp")):
            if fname.endswith(".pdf"):
                mime = "application/pdf"
            parts.append({"inline_data": {"mime_type": mime or "application/pdf",
                                          "data": base64.b64encode(data).decode()}})
            parts[0]["text"] += "\n\n(The teacher uploaded a file — use ONLY its content. Do not invent facts not in it.)"
        elif fname.endswith(OFFICE_EXT):
            # Best path: convert to PDF and let Gemini SEE the slides/diagrams.
            pdf = _office_to_pdf(data, fname)
            if pdf:
                parts.append({"inline_data": {"mime_type": "application/pdf",
                                              "data": base64.b64encode(pdf).decode()}})
                parts[0]["text"] += "\n\n(The teacher uploaded a presentation/document — read ALL slides/pages and use ONLY its content.)"
            else:
                # Fallback: extract text if conversion fails.
                try:
                    if fname.endswith(".pptx"):
                        text = _extract_pptx(data)
                    elif fname.endswith(".docx"):
                        text = _extract_docx(data)
                    else:
                        text = data.decode("utf-8", errors="ignore")
                except Exception as e:
                    raise HTTPException(422, f"Could not read this file. Please re-save it as a PDF and upload again. ({e})")
                parts.append({"text": "\n\nUPLOADED DOCUMENT CONTENT (use ONLY this):\n" + text[:200000]})
        else:
            text = data.decode("utf-8", errors="ignore")
            parts.append({"text": "\n\nUPLOADED DOCUMENT CONTENT (use ONLY this):\n" + text[:200000]})

    answer, model = await _generate(parts)
    return JSONResponse({"answer": answer, "model": model})


# Serve the front-end app (index.html, QR images). Mounted LAST so /api/* wins.
if os.path.isdir("site"):
    app.mount("/", StaticFiles(directory="site", html=True), name="site")
