# app.py
import streamlit as st
import requests
import json
import re
from pptx import Presentation
from pptx.util import Pt, Inches
from io import BytesIO
from typing import List, Dict

# ---------- Config ----------
st.set_page_config(page_title="Smart Presentation Builder — Generative AI", layout="centered")

DEFAULT_MODEL = "google/flan-t5-small"  # inference API model
HF_API_URL_TEMPLATE = "https://api-inference.huggingface.co/models/{}"

# ---------- Helpers: Prompt & Parsing ----------
def build_prompt(topic: str, num_slides: int, bullets_per_slide: int) -> str:
    return (
        f"Create {num_slides} PowerPoint slides about the topic: \"{topic}\".\n"
        "Return output STRICTLY as a JSON array (no other text). Format:\n"
        "[\n"
        "  {\"title\":\"Slide Title\",\"bullets\":[\"b1\",\"b2\",\"b3\"]},\n"
        "  ...\n"
        "]\n"
        f"Each slide should have {bullets_per_slide} bullets. Keep bullets concise (<=12 words)."
    )

def extract_json_from_text(text: str) -> List[Dict]:
    text = text.strip()
    # Remove markdown fences
    text = text.replace("```json", "").replace("```", "")
    # Attempt direct load
    try:
        return json.loads(text)
    except Exception:
        # Find first JSON array in the text
        m = re.search(r"(\[.*\])", text, re.S)
        if not m:
            raise ValueError("No JSON array found in model output.")
        candidate = m.group(1)
        return json.loads(candidate)

# ---------- Helpers: HuggingFace Inference API ----------
def call_hf_inference(prompt: str, model: str, hf_token: str, timeout: int = 60) -> str:
    url = HF_API_URL_TEMPLATE.format(model)
    headers = {}
    if hf_token:
        headers["Authorization"] = f"Bearer {hf_token}"
    payload = {"inputs": prompt, "parameters": {"max_new_tokens": 256, "temperature": 0.2}}
    resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
    # On success HF returns JSON for pipeline output
    if resp.status_code == 200:
        j = resp.json()
        # HF sometimes returns list or dict; extract text accordingly
        if isinstance(j, list) and len(j) and "generated_text" in j[0]:
            return j[0]["generated_text"]
        # For some models / endpoints: the API returns a string directly
        if isinstance(j, dict) and "generated_text" in j:
            return j["generated_text"]
        # If HF returns raw string (rare), try to use it
        if isinstance(j, str):
            return j
        # If HF returns other formats, convert to string
        return str(j)
    else:
        # bubble up meaningful error
        raise RuntimeError(f"HuggingFace API Error {resp.status_code}: {resp.text}")

# ---------- Fallback: Simple formatter (no AI) ----------
def fallback_split_to_slides(text: str, num_slides: int, bullets_per_slide: int) -> List[Dict]:
    # Split on double newline into blocks
    blocks = [b.strip() for b in re.split(r"\n\s*\n", text) if b.strip()]
    slides = []
    for i in range(num_slides):
        if i < len(blocks):
            lines = [l.strip() for l in blocks[i].splitlines() if l.strip()]
            title = lines[0] if len(lines) > 0 else f"Slide {i+1}"
            bullets = lines[1:1+bullets_per_slide] if len(lines) > 1 else [f"Point {j+1}" for j in range(bullets_per_slide)]
            # ensure bullets count
            while len(bullets) < bullets_per_slide:
                bullets.append(f"Point {len(bullets)+1}")
        else:
            title = f"Slide {i+1}"
            bullets = [f"Point {j+1}" for j in range(bullets_per_slide)]
        slides.append({"title": title, "bullets": bullets})
    return slides

# ---------- PPTX Builder ----------
def create_pptx(slides: List[Dict], deck_title: str = "Smart Presentation") -> BytesIO:
    prs = Presentation()
    # Title slide
    title_layout = prs.slide_layouts[0] if len(prs.slide_layouts) > 0 else prs.slide_layouts[1]
    slide = prs.slides.add_slide(title_layout)
    if slide.shapes.title:
        slide.shapes.title.text = deck_title

    # Content slides
    for s in slides:
        layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]
        sl = prs.slides.add_slide(layout)
        if sl.shapes.title:
            sl.shapes.title.text = s.get("title", "Untitled")
        # get body placeholder if present
        try:
            tf = sl.shapes.placeholders[1].text_frame
            tf.clear()
            for i, b in enumerate(s.get("bullets", [])):
                if i == 0:
                    tf.text = b
                else:
                    p = tf.add_paragraph()
                    p.text = b
                    p.level = 0
        except Exception:
            # fallback: add textbox
            left = Inches(0.5); top = Inches(1.7); width = Inches(9); height = Inches(4.5)
            tb = sl.shapes.add_textbox(left, top, width, height)
            tf = tb.text_frame
            tf.text = ""
            for i, b in enumerate(s.get("bullets", [])):
                if i == 0:
                    tf.text = b
                else:
                    p = tf.add_paragraph()
                    p.text = b

    bio = BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio

# ---------- Streamlit UI ----------
st.header("Smart Presentation Builder — Generative AI")
st.markdown(
    "This app can generate slide content using a generative model (Hugging Face Inference API). "
    "If you don't provide a Hugging Face token it will fall back to a local formatter (no external AI)."
)

col1, col2 = st.columns([3,1])
with col1:
    topic = st.text_input("Presentation topic (short):", placeholder="e.g., Machine Learning in Healthcare")
    user_text = st.text_area("Optional: paste detailed notes / outline (if you want the model to use it)", height=220,
                             placeholder="Optional: Add supporting text or leave blank to generate from topic only.")
with col2:
    st.write("Model & Options")
    hf_token = st.text_input("Hugging Face API token (optional)", type="password", help="Create at https://huggingface.co/settings/tokens")
    model = st.selectbox("HF model (inference API)", [DEFAULT_MODEL, "google/flan-t5-base", "google/flan-t5-small"], index=0)
    num_slides = st.number_input("Number of slides", min_value=1, max_value=20, value=6)
    bullets_per_slide = st.number_input("Bullets per slide", min_value=1, max_value=6, value=3)
    st.markdown("**Tip:** If you paste a HF token the app will use the model to generate content from your topic/notes.")

generate = st.button("Generate Presentation (AI)")

if generate:
    if not topic and not user_text:
        st.error("Please provide a topic or paste notes to generate slides.")
    else:
        # Build prompt
        prompt_source = (user_text.strip() if user_text.strip() else topic.strip())
        prompt = build_prompt(prompt_source, int(num_slides), int(bullets_per_slide))

        slides = None
        raw_output = None
        # Try AI path if token provided
        if hf_token:
            st.info("Calling Hugging Face Inference API — this may take a few seconds.")
            try:
                raw_output = call_hf_inference(prompt, model, hf_token)
                slides = extract_json_from_text(raw_output)
            except Exception as e:
                st.warning(f"Hugging Face API failed: {e}. Falling back to local formatter.")
                slides = fallback_split_to_slides(user_text if user_text else topic, int(num_slides), int(bullets_per_slide))
        else:
            st.info("No HF token provided — using local deterministic formatter.")
            slides = fallback_split_to_slides(user_text if user_text else topic, int(num_slides), int(bullets_per_slide))

        # Validate slides structure
        cleaned_slides = []
        for s in slides[:int(num_slides)]:
            t = s.get("title", "").strip() if isinstance(s, dict) else str(s)
            bullets = s.get("bullets", []) if isinstance(s, dict) else []
            # normalize bullets
            bullets = [str(b).strip() for b in bullets][:int(bullets_per_slide)]
            while len(bullets) < int(bullets_per_slide):
                bullets.append(" ")
            cleaned_slides.append({"title": t or "Untitled", "bullets": bullets})

        # Build PPTX
        with st.spinner("Creating PPTX..."):
            pptx_bytes = create_pptx(cleaned_slides, deck_title=topic or "AI Presentation")
        st.success("Presentation created ✅")
        st.download_button("Download PPTX", data=pptx_bytes, file_name=(topic or "presentation").replace(" ", "_") + ".pptx",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        st.markdown("### Slide preview")
        for i, s in enumerate(cleaned_slides, start=1):
            st.markdown(f"**Slide {i} — {s['title']}**")
            for b in s["bullets"]:
                st.write("- " + b)

# ---------- If user uploaded an existing ppt file earlier, show link (developer note) ----------
# If you have an existing local pptx generated earlier on the server, you can present it:
# (developer instruction: path the user previously uploaded)
LOCAL_EXISTING_PATH = "/mnt/data/ai_presentation (2).pptx"
try:
    import os
    if os.path.exists(LOCAL_EXISTING_PATH):
        st.markdown("----")
        st.markdown("**Previously generated file detected on the server:**")
        st.write(LOCAL_EXISTING_PATH)
        # provide a download button that reads the file
        with open(LOCAL_EXISTING_PATH, "rb") as f:
            data = f.read()
            st.download_button("Download the previously generated PPT", data=data, file_name="ai_presentation_existing.pptx")
except Exception:
    pass
