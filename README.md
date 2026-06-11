# EduGen Pipeline

5-stage Gemini LLM pipeline that streams educational content to the browser in real time via SSE.

## Setup

```bash
pip install -r requirements.txt
```

Get a free Gemini API key at: https://aistudio.google.com/app/apikey

```bash
# Windows PowerShell
echo "GEMINI_API_KEY=your_key_here" > .env

# Then start the server
uvicorn main:app --reload --port 8000
```

Open http://localhost:8000

## Pipeline Stages

| # | Stage | Type | What it does |
|---|-------|------|--------------|
| 1 | Intent Classifier | LLM | Parses student prompt → topic, output type, grade, complexity |
| 2 | RAG Enrichment | LLM | Simulates NCERT vector DB retrieval → chunks, prerequisites, misconceptions |
| 3 | Output Router | Logic | Picks video/slides/audio/animation template, no LLM call |
| 4 | Prompt Enhancer | LLM | Builds full structured content spec (scenes/slides/keyframes) |
| 5 | Script Generator | LLM | Final narration, TTS config, mind map, key takeaways |
