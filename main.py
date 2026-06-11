import asyncio, json, os, re, io, uuid
from pathlib import Path
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
import google.generativeai as genai
from dotenv import load_dotenv

# ── bootstrap ──────────────────────────────────────────────────────────────────
load_dotenv()
genai.configure(api_key=os.getenv("GEMINI_API_KEY"))
MODEL_NAME = os.getenv("GEMINI_MODEL", "gemini-1.5-flash")
model = genai.GenerativeModel(MODEL_NAME)

GENERATED_DIR = Path("generated")
file_registry: dict = {}   # file_id → (Path, display_filename)

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)
app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/")
async def root():
    return FileResponse("static/index.html")


@app.get("/api/info")
async def info():
    return {"model": MODEL_NAME}


# ── helpers ────────────────────────────────────────────────────────────────────

def parse_llm_json(text: str):
    """Strip markdown fences then parse JSON."""
    text = text.strip()
    text = re.sub(r'^```(?:json)?\s*', '', text)
    text = re.sub(r'\s*```$', '', text)
    return json.loads(text.strip())


async def gemini_call(prompt: str):
    """Call Gemini in a thread; retry once with a stricter instruction on bad JSON."""
    r = await asyncio.to_thread(model.generate_content, prompt)
    try:
        return parse_llm_json(r.text)
    except Exception:
        r2 = await asyncio.to_thread(
            model.generate_content,
            prompt + "\n\nRETURN ONLY RAW JSON. No markdown, no backticks, no explanation.",
        )
        return parse_llm_json(r2.text)


def sse(stage: str, status: str, result=None, error=None) -> str:
    payload = {"stage": stage, "status": status}
    if result is not None:
        payload["result"] = result
    if error is not None:
        payload["error"] = error
    return f"data: {json.dumps(payload)}\n\n"


# ── PPT builder ────────────────────────────────────────────────────────────────

def _make_mindmap_image(mind_map: dict) -> io.BytesIO:
    """Render mind_map JSON as a matplotlib figure and return PNG bytes."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import numpy as np

    central  = mind_map.get("central_topic") or "Topic"
    branches = mind_map.get("branches") or []

    fig, ax = plt.subplots(figsize=(13, 6.2))
    fig.patch.set_facecolor("#0a0e1a")
    ax.set_facecolor("#0a0e1a")
    ax.set_xlim(-1.4, 1.4)
    ax.set_ylim(-0.72, 0.72)
    ax.axis("off")

    cx, cy = 0.0, 0.0
    n = max(len(branches), 1)

    for i, b in enumerate(branches):
        angle = 2 * np.pi * i / n - np.pi / 2
        bx = 0.72 * np.cos(angle)
        by = 0.42 * np.sin(angle)

        ax.plot([cx, bx], [cy, by], color="#334155", lw=1.5, zorder=0)

        branch_name = str(b.get("branch") or "")[:22]
        ax.text(
            bx, by, branch_name, ha="center", va="center",
            fontsize=9, color="white", fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.4", facecolor="#8b7cf8", edgecolor="none"),
            zorder=2,
        )

        leaves = (b.get("leaves") or [])[:4]
        nl = len(leaves)
        for j, leaf in enumerate(leaves):
            spread = 0.45 / max(nl, 1)
            la = angle + (j - (nl - 1) / 2) * spread
            lx = bx + 0.26 * np.cos(la)
            ly = by + 0.18 * np.sin(la)
            ax.plot([bx, lx], [by, ly], color="#1e2d45", lw=1.0, zorder=0)
            ax.text(
                lx, ly, str(leaf or "")[:20], ha="center", va="center",
                fontsize=7, color="#94a3b8",
                bbox=dict(boxstyle="round,pad=0.3", facecolor="#1a2236", edgecolor="#334155"),
                zorder=2,
            )

    # Central node drawn last so it sits on top
    ax.text(
        cx, cy, central, ha="center", va="center",
        fontsize=12, color="#0a0e1a", fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.6", facecolor="#38bd96", edgecolor="none"),
        zorder=3,
    )

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=150, bbox_inches="tight", facecolor="#0a0e1a")
    plt.close(fig)
    buf.seek(0)
    return buf


def build_pptx(
    intent: dict, rag: dict, enhanced: dict, script: dict,
    final_type: str, grade: str, domain: str,
) -> tuple:
    """Build a .pptx from pipeline JSON. Returns (file_id, filename, path, slide_count)."""
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor

    # Design tokens (mirror the frontend CSS variables)
    C_BG    = RGBColor(0x0a, 0x0e, 0x1a)
    C_SURF  = RGBColor(0x11, 0x18, 0x27)
    C_SURF2 = RGBColor(0x1a, 0x22, 0x36)
    C_DARK  = RGBColor(0x0d, 0x14, 0x24)
    C_TEAL  = RGBColor(0x38, 0xbd, 0x96)
    C_AMBER = RGBColor(0xf5, 0xa6, 0x23)
    C_GOLD  = RGBColor(0xfc, 0xd6, 0x8a)
    C_PURP  = RGBColor(0x8b, 0x7c, 0xf8)
    C_TEXT  = RGBColor(0xe2, 0xe8, 0xf0)
    C_MUTED = RGBColor(0x64, 0x74, 0x8b)
    C_SLATE = RGBColor(0x94, 0xa3, 0xb8)
    C_AMBOX = RGBColor(0x2a, 0x1a, 0x08)

    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def new_slide():
        s = prs.slides.add_slide(blank)
        fill = s.background.fill
        fill.solid()
        fill.fore_color.rgb = C_BG
        return s

    def add_rect(s, l, t, w, h, color):
        sh = s.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = color
        sh.line.fill.background()
        return sh

    def add_txt(s, text, l, t, w, h, size=13, color=None, bold=False):
        if color is None:
            color = C_TEXT
        tb = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = str(text or "")
        run = p.runs[0] if p.runs else p.add_run()
        run.font.size      = Pt(size)
        run.font.color.rgb = color
        run.font.bold      = bold
        run.font.name      = "Calibri"

    # Pull data with safe fallbacks so every value comes from the pipeline JSON
    topic      = str(intent.get("topic") or enhanced.get("title") or "Educational Content")
    subtopic   = str(intent.get("subtopic") or "")
    complexity = str(intent.get("complexity") or "")
    objectives = list(enhanced.get("learning_objectives") or [])
    vocab      = list(enhanced.get("vocabulary_introduced") or [])
    fun_fact   = str(enhanced.get("fun_fact") or "")
    content    = list(script.get("content") or [])
    takeaways  = list(script.get("key_takeaways") or [])
    mm         = dict(script.get("mind_map") or {})

    # ── SLIDE 1 · Title ───────────────────────────────────────────────
    s = new_slide()
    add_rect(s, 0, 2.85, 0.12, 1.1, C_TEAL)
    add_txt(s, topic,    0.35, 2.45, 9.5, 1.0,  size=34, bold=True)
    if subtopic:
        add_txt(s, subtopic, 0.35, 3.6,  9.5, 0.55, size=19, color=C_TEAL)
    add_txt(s, f"Grade {grade}  ·  {domain.title()}  ·  {final_type.title()}",
            0.35, 4.3, 9.5, 0.4, size=13, color=C_MUTED)
    if complexity:
        add_txt(s, complexity.upper(), 0.35, 4.8, 4.0, 0.35, size=11, color=C_AMBER)
    add_txt(s, f"EduGen Pipeline · {MODEL_NAME}", 10.0, 7.0, 3.2, 0.35, size=9, color=C_MUTED)

    # ── SLIDE 2 · Learning Objectives ─────────────────────────────────
    if objectives:
        s = new_slide()
        add_txt(s, "Learning Objectives", 0.5, 0.35, 12, 0.65, size=22, color=C_TEAL, bold=True)
        add_rect(s, 0.5, 1.1, 3.5, 0.04, C_TEAL)
        for i, obj in enumerate(objectives[:6]):
            y = 1.4 + i * 0.73
            add_rect(s, 0.5, y + 0.13, 0.09, 0.09, C_TEAL)
            add_txt(s, str(obj), 0.75, y, 11.8, 0.62, size=14)

    # ── SLIDES · One per scene/segment ────────────────────────────────
    for item in content:
        s = new_slide()
        add_rect(s, 0, 0, 13.33, 1.1, C_DARK)

        header = f"Scene {item.get('id','')}  ·  {item.get('title','')}"
        add_txt(s, header, 0.4, 0.22, 9.5, 0.6, size=15, color=C_TEAL, bold=True)

        tts   = item.get("tts_config") or {}
        chips = (f"⏱ {item.get('duration_s', 0)}s   "
                 f"🎙 {tts.get('voice','')}   "
                 f"▶▶ {tts.get('speed', 1.0)}x")
        add_txt(s, chips, 9.5, 0.27, 3.6, 0.5, size=10, color=C_MUTED)

        # Narration (left ~58%)
        add_txt(s, "NARRATION", 0.5, 1.25, 4, 0.3, size=9, color=C_MUTED, bold=True)
        add_rect(s, 0.5, 1.6, 7.5, 2.3, C_SURF2)
        add_txt(s, item.get("full_narration", ""), 0.65, 1.72, 7.2, 2.1, size=13)

        add_txt(s, "ANALOGY 💡", 0.5, 4.05, 4, 0.3, size=9, color=C_MUTED, bold=True)
        add_rect(s, 0.5, 4.4, 7.5, 1.2, C_AMBOX)
        add_txt(s, item.get("analogy", ""), 0.65, 4.52, 7.2, 1.0, size=12, color=C_GOLD)

        # Key visual (right ~40%)
        add_txt(s, "KEY VISUAL", 8.3, 1.25, 4.5, 0.3, size=9, color=C_MUTED, bold=True)
        add_rect(s, 8.3, 1.6, 4.7, 4.0, C_SURF)
        add_txt(s, item.get("key_visual", ""), 8.45, 1.72, 4.4, 3.8, size=12, color=C_SLATE)

    # ── SLIDE · Mind Map ──────────────────────────────────────────────
    if mm.get("central_topic"):
        s = new_slide()
        add_txt(s, "Mind Map", 0.5, 0.2, 8, 0.55, size=20, color=C_PURP, bold=True)
        img_buf = _make_mindmap_image(mm)
        s.shapes.add_picture(img_buf, Inches(0.3), Inches(0.85), Inches(12.7), Inches(6.3))

    # ── SLIDE · Key Takeaways ─────────────────────────────────────────
    if takeaways:
        s = new_slide()
        add_txt(s, "Key Takeaways", 0.5, 0.35, 12, 0.65, size=22, color=C_AMBER, bold=True)
        add_rect(s, 0.5, 1.1, 3.5, 0.04, C_AMBER)
        for i, t in enumerate(takeaways[:7]):
            y = 1.4 + i * 0.73
            add_rect(s, 0.5,  y, 0.06, 0.6, C_TEAL)
            add_rect(s, 0.56, y, 11.8, 0.6, C_SURF2)
            add_txt(s, f"{i+1}. {t}", 0.75, y + 0.1, 11.4, 0.45, size=13)

    # ── SLIDE · Vocabulary ────────────────────────────────────────────
    if vocab:
        s = new_slide()
        add_txt(s, "Vocabulary Introduced", 0.5, 0.35, 12, 0.65, size=22, color=C_TEAL, bold=True)
        add_rect(s, 0.5, 1.1, 4.0, 0.04, C_TEAL)
        for i, word in enumerate(vocab[:12]):
            col = i % 3
            row = i // 3
            x = 0.5 + col * 4.2
            y = 1.4 + row * 1.0
            add_rect(s, x,        y, 3.9,  0.7, C_SURF2)
            add_rect(s, x,        y, 0.06, 0.7, C_TEAL)
            add_txt(s, str(word), x + 0.15, y + 0.17, 3.6, 0.45, size=14, bold=True)

    # ── SLIDE · Fun Fact ──────────────────────────────────────────────
    if fun_fact:
        s = new_slide()
        add_rect(s, 0, 2.2, 13.33, 3.1, C_SURF)
        add_txt(s, "💡 Fun Fact", 0.5, 1.85, 12, 0.7, size=20, color=C_AMBER, bold=True)
        add_txt(s, fun_fact, 1.2, 2.75, 11.0, 2.3, size=16)

    # ── Save ──────────────────────────────────────────────────────────
    GENERATED_DIR.mkdir(exist_ok=True)
    file_id  = str(uuid.uuid4())
    safe     = re.sub(r"[^\w\s-]", "", topic).strip().replace(" ", "_")[:40]
    filename = f"{safe}_G{grade}_{final_type}.pptx"
    path     = GENERATED_DIR / f"{file_id}.pptx"
    prs.save(str(path))

    return file_id, filename, path, len(prs.slides)


# ── request model ──────────────────────────────────────────────────────────────

class PipelineRequest(BaseModel):
    prompt: str
    grade: str = "10"
    domain: str = "mathematics"
    outputType: str = "auto"


# ── pipeline route ─────────────────────────────────────────────────────────────

@app.post("/api/run")
async def run_pipeline(body: PipelineRequest):
    """
    Streams SSE events for each of the 6 pipeline stages.
    Each stage emits: {status:"running"} → {status:"done", result:{...}} or {status:"error"}.
    """

    async def generate():
        intent:    dict = {}
        rag:       dict = {}
        enhanced:  dict = {}
        script:    dict = {}
        final_type: str = "video"

        # ── STAGE 1 · Intent Classifier ───────────────────────────────
        try:
            yield sse("intent", "running")
            intent_prompt = f"""You are an intent classifier for an AI education platform.
Return ONLY valid JSON:
{{
  "topic": "string",
  "subtopic": "string",
  "output_type": "video|slides|audio|animation",
  "audience": {{"grade": 10, "domain": "string"}},
  "complexity": "introductory|intermediate|advanced",
  "inferred_from": "string"
}}
No markdown. Pure JSON only.

Student prompt: {body.prompt}
Profile: Grade {body.grade}, Domain: {body.domain}, Output preference: {body.outputType}"""
            intent = await gemini_call(intent_prompt)
            yield sse("intent", "done", result=intent)
        except Exception as e:
            yield sse("intent", "error", error=str(e))

        # ── STAGE 2 · RAG Context Enrichment ──────────────────────────
        try:
            yield sse("rag", "running")
            rag_prompt = f"""You are a RAG simulation engine for an Indian K-12 education platform.
Simulate retrieving the 3 most relevant NCERT curriculum chunks from a vector database.
Return ONLY valid JSON:
{{
  "retrieved_chunks": [
    {{"chunk_id": "string", "source": "string", "relevance_score": 0.95, "content": "string (max 60 words)"}}
  ],
  "prerequisite_concepts": ["string"],
  "common_misconceptions": ["string"]
}}
No markdown. Pure JSON only.

Topic: {intent.get('topic', 'algebra')} — {intent.get('subtopic', 'linear equations')}
Grade: {body.grade}, Domain: {body.domain}"""
            rag = await gemini_call(rag_prompt)
            yield sse("rag", "done", result=rag)
        except Exception as e:
            yield sse("rag", "error", error=str(e))

        # ── STAGE 3 · Output Router (pure logic) ──────────────────────
        try:
            final_type = (
                body.outputType if body.outputType != "auto"
                else intent.get("output_type", "video")
            )
            templates = {
                "video":        "video_enhancer_v2 — scene visual prompts + TTS narration + FFmpeg stitch",
                "slides":       "slides_enhancer_v1 — slide hierarchy + bullets + speaker notes",
                "audio":        "audio_enhancer_v1 — narration pacing + chapter timestamps",
                "animation":    "animation_enhancer_v1 — Manim/Lottie keyframe descriptions",
                "audio_images": "audio_images_enhancer_v1 — narration + image gen prompts",
            }
            router_result = {
                "selected_output_type": final_type,
                "loaded_template":      templates.get(final_type, templates["video"]),
                "vocabulary_constraint": f"NCERT Grade {body.grade} only",
                "content_safety":        "K-12 safe, curriculum-aligned",
                "fallback_chain":        [final_type, "audio", "slides"],
            }
            yield sse("router", "done", result=router_result)
        except Exception as e:
            yield sse("router", "error", error=str(e))

        # ── STAGE 4 · Prompt Enhancer ──────────────────────────────────
        try:
            yield sse("enhancer", "running")
            if final_type in ("video", "audio_images"):
                schema = {
                    "title": "string", "total_duration_s": 120,
                    "learning_objectives": ["string"],
                    "scenes": [{"scene_id": 1, "concept": "string", "duration_s": 30,
                                "visual_prompt": "string", "narration_hint": "string",
                                "transition": "cut|dissolve|fade"}],
                    "vocabulary_introduced": ["string"], "fun_fact": "string", "summary": "string",
                }
            elif final_type == "slides":
                schema = {
                    "title": "string", "learning_objectives": ["string"],
                    "slides": [{"slide_id": 1, "title": "string", "bullets": ["string"],
                                "visual_suggestion": "string", "speaker_note": "string"}],
                    "vocabulary_introduced": ["string"], "fun_fact": "string", "summary": "string",
                }
            elif final_type == "animation":
                schema = {
                    "title": "string", "tool": "Manim|Lottie", "learning_objectives": ["string"],
                    "keyframes": [{"frame_id": 1, "concept": "string",
                                   "animation_description": "string", "duration_s": 10,
                                   "narration": "string"}],
                    "vocabulary_introduced": ["string"], "fun_fact": "string", "summary": "string",
                }
            else:
                schema = {
                    "title": "string", "total_duration_s": 120, "learning_objectives": ["string"],
                    "segments": [{"segment_id": 1, "concept": "string", "duration_s": 30,
                                  "narration": "string", "pacing": "normal|slow|fast"}],
                    "vocabulary_introduced": ["string"], "fun_fact": "string", "summary": "string",
                }
            enhancer_prompt = f"""You are an educational content architect for Indian K-12 students.
Grade {body.grade} NCERT vocabulary only. Tone: conversational, encouraging, second-person.
Output type: {final_type}
Return ONLY valid JSON matching this schema: {json.dumps(schema)}
No markdown. Pure JSON only.

Student request: {body.prompt}
Intent: {json.dumps(intent)}
RAG context: {json.dumps([c.get('content', '') for c in rag.get('retrieved_chunks', [])])}
Prerequisites: {rag.get('prerequisite_concepts', [])}
Misconceptions to address: {rag.get('common_misconceptions', [])}"""
            enhanced = await gemini_call(enhancer_prompt)
            yield sse("enhancer", "done", result=enhanced)
        except Exception as e:
            yield sse("enhancer", "error", error=str(e))

        # ── STAGE 5 · Script Generator ─────────────────────────────────
        try:
            yield sse("script", "running")
            script_prompt = f"""You are an educational script writer for Grade {body.grade} Indian K-12 students.
Tone: friendly, conversational, second-person. Use simple real-life analogies.
Return ONLY valid JSON:
{{
  "script_version": "1.0",
  "output_type": "{final_type}",
  "content": [
    {{
      "id": 1,
      "title": "string",
      "full_narration": "string (3-5 sentences, grade-appropriate language)",
      "key_visual": "string",
      "duration_s": 30,
      "analogy": "string",
      "tts_config": {{"voice": "friendly_female|friendly_male", "speed": 1.0, "pause_after_s": 0.5}}
    }}
  ],
  "total_word_count": 200,
  "estimated_duration_s": 120,
  "mind_map": {{
    "central_topic": "string",
    "branches": [{{"branch": "string", "leaves": ["string"]}}]
  }},
  "key_takeaways": ["string"]
}}
No markdown. Pure JSON only.

Content spec: {json.dumps(enhanced)}
Output type: {final_type}
Grade: {body.grade}"""
            script = await gemini_call(script_prompt)
            yield sse("script", "done", result=script)
        except Exception as e:
            yield sse("script", "error", error=str(e))

        # ── STAGE 6 · File Assembly (PPT) ──────────────────────────────
        try:
            yield sse("assembler", "running")
            file_id, filename, path, slide_count = await asyncio.to_thread(
                build_pptx,
                intent, rag, enhanced, script, final_type, body.grade, body.domain,
            )
            file_registry[file_id] = (path, filename)
            assembler_result = {
                "file_id":      file_id,
                "filename":     filename,
                "download_url": f"/api/download/{file_id}",
                "slide_count":  slide_count,
                "output_type":  final_type,
            }
            yield sse("assembler", "done", result=assembler_result)
        except Exception as e:
            yield sse("assembler", "error", error=str(e))

        yield sse("pipeline", "complete")

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


# ── download route ─────────────────────────────────────────────────────────────

@app.get("/api/download/{file_id}")
async def download_file(file_id: str):
    entry = file_registry.get(file_id)
    if not entry:
        raise HTTPException(status_code=404, detail="File not found or session expired")
    path, filename = entry
    return FileResponse(
        str(path),
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )
