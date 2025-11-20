# Smart Presentation Builder — Generative AI

This Streamlit app generates PowerPoint slides using a generative model via the Hugging Face Inference API.
It falls back to a local formatter if no token is provided.

## Run locally
1. pip install -r requirements.txt
2. streamlit run app.py

## Deployment
Push to GitHub and deploy at https://share.streamlit.io.

## Usage
- (Optional) Generate a free Hugging Face token at https://huggingface.co/settings/tokens and paste it in the sidebar for AI-powered slide generation.
- If no token is provided, the app will format your pasted notes into slides deterministically.
