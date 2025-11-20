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

HF_URL_TEMPLATE = "https://api-inference.huggingface.co/models/{}"
DEFAULT_MODEL = "google/flan-t5-small"


# ---------- Prompt Builder (Academic Style) ----------
def build_prompt(topic: str, slide_count: int, bullets: int) -> str:
    return f"""
    Create a professional academic presentation about "{topic}".

    Return output STRICTLY as pure JSON array ONLY like:
    [
      {{
        "title": "Slide Title",
        "bullets": [
          "Short bullet",
          "Short bullet"
        ],
        "descriptions": [
          "1 sentence explanation for bullet 1.",
          "1 sentence explanation for bullet 2."
        ]
      }}
    ]

    Requirements:
    - Create exactly {slide_count} slides.
    - Each slide must have {bullets} bullets.
    - Provide one academic description per bullet.
    - No extra text. No Markdown. JSON only.
    """


# ---------- Extract JSON ----------
def extract_json(result: str):
    result = result.replace("```json", "").replace("```", "").strip()
    try:
        return json.loads(result)
    except:
        match = re.search(r"(\[.*\])", result, re.S)
        if not match:
            raise ValueError("Invalid model output — JSON not found.")
        return json.loads(match.group(1))


# ---------- HF API Call ----------
def call_hf(prompt: str, model: str, token: str):
    headers = {"Authorization": f"Bearer {token}"} if token else {}
    response = requests.post(
        HF_URL_TEMPLATE.format(model),
        headers=headers,
        json={"inputs": prompt, "parameters": {"max_new_tokens": 400}},
        timeout=60
    )

    if response.status_code != 200:
        raise RuntimeError(f"HF Error {response.status_code}: {response.text}")

    data = response.json()
    if isinstance(data, list) and len(data) and "generated_text" in data[0]:
        return data[0]["generated_text"]
    return str(data)


# ---------- Fallback if No Token ----------
def fallback(topic: str, slides: int, bullets: int):
    return [
        {
            "title": f"{topic} - {i+1}",
            "bullets": [f"Point {j+1}" for j in range(bullets)],
            "descriptions": [f"Description for point {j+1}." for j in range(bullets)]
        }
        for i in range(slides)
    ]


# ---------- PPT Creator ----------
def create_ppt(slides: List[Dict], title: str):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title

    for s in slides:
        sl = prs.slides.add_slide(prs.slide_layouts[1])
        sl.shapes.title.text = s["title"]

        body = sl.shapes.placeholders[1].text_frame
        body.clear()

        for i, bullet in enumerate(s["bullets"]):
            if i == 0:
                body.text = bullet
            else:
                p = body.add_paragraph()
                p.text = bullet

        # descriptions
        for desc in s["descriptions"]:
            p = body.add_paragraph()
            p.text = "→ " + desc
            p.level = 1

    fp = BytesIO()
    prs.save(fp)
    fp.seek(0)
    return fp


# ---------- UI ----------
st.title("🎯 Smart Presentation Builder — Generative AI")
topic = st.text_input("Topic:", placeholder="e.g., Machine Learning in Healthcare")
token = st.text_input("Hugging Face API Token (optional)", type="password")

col1, col2 = st.columns(2)
with col1:
    slide_count = st.slider("Number of Slides", 3, 15, 6)
with col2:
    bullets = st.slider("Bullets per Slide", 2, 6, 3)

if st.button("Generate Presentation"):
    if not topic:
        st.error("Please enter a topic.")
    else:
        with st.spinner("Generating content..."):
            try:
                if token:
                    prompt = build_prompt(topic, slide_count, bullets)
                    result = call_hf(prompt, DEFAULT_MODEL, token)
                    slides = extract_json(result)
                else:
                    st.warning("No API token — Using local basic generation.")
                    slides = fallback(topic, slide_count, bullets)

                ppt = create_ppt(slides, topic)
                st.success("Done! Download below 👇")

                st.download_button(
                    "📥 Download PPT",
                    data=ppt,
                    file_name=f"{topic.replace(' ', '_')}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )

                st.markdown("---")
                st.subheader("Slide Preview")
                for i, s in enumerate(slides):
                    st.markdown(f"### Slide {i+1} — {s['title']}")
                    for j, b in enumerate(s["bullets"]):
                        st.write(f"- **{b}**")
                        st.write(f"  → {s['descriptions'][j]}")

            except Exception as e:
                st.error(f"Error: {e}")
