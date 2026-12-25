# Etsy Product Studio

Turn one product idea into a complete Etsy listing package:

| You give | You get |
|---|---|
| A text prompt (and/or a voice message) | A professional automated **Excel workbook** (.xlsx) |
| A reference thumbnail image (optional) | **5-10 Etsy thumbnails** (PNG, 2000 x 1500) + ZIP |
| | A **5-15 second how-to video** (MP4, 1080p) |
| A colour image / an existing Excel (optional) | Customer **blank** + **sample-data** workbooks, a **PDF guide**, **Etsy listing text** (title, 13 tags, description), README and a final **ZIP** |
| | A **quality report** (passed / failed / warnings / corrections) and **product history** |

Gemini plans the product as short JSON. Deterministic Python code (OpenPyXL, Pillow, MoviePy, ReportLab) builds every file.
Nothing the AI writes is ever executed as code. Without an API key the app still works with a built-in offline builder.

**Pages:** Dashboard · Create New Product · Workbook Editor · Thumbnail Studio · Video Studio · Product History · Settings.

**Honest limits:** formulas are only called "recalculated" when LibreOffice really ran (it does on Streamlit Cloud through `packages.txt`). The offline builder covers finance, business, task and habit planners; other niches need a Gemini key. An uploaded Excel is used as structural inspiration, not edited in place. Charts inside Excel are native Excel charts (Plotly is not used). **Streamlit Cloud storage is temporary**: history disappears when the app restarts, so download your ZIPs.

---

## 1. Create the GitHub repository
1. Go to <https://github.com> and sign in (create a free account if needed).
2. Click **+** (top right) > **New repository**. Name it `etsy-product-studio`, choose **Public** (Streamlit's free tier needs a public repo, or connect a private one), tick **Add a README**, click **Create repository**.

## 2. Upload the project files
1. In your new repo click **Add file > Upload files**.
2. Drag in **all** project files (see the list below) so they sit in the **repository root**, not inside another folder.
3. The hidden `.streamlit` folder matters: upload `.streamlit/config.toml` and `.streamlit/secrets.toml.example` (use *Add file > Create new file*, type `.streamlit/config.toml` as the name and paste the contents, if drag-and-drop skips hidden folders).
4. Also add `.gitignore`. Click **Commit changes**.
5. **Never upload** `.streamlit/secrets.toml` or any file containing your API key.

Files needed in the repo root:
```
app.py            ai_engine.py       excel_engine.py     thumbnail_engine.py   video_engine.py
voice_engine.py   preview_engine.py  pdf_engine.py       pipeline.py           validator.py
utils.py          design.py          blueprints.py       config.py
listing.py        history.py
requirements.txt  packages.txt       README.md           .gitignore
.streamlit/config.toml     .streamlit/secrets.toml.example
```

## 3. Get a Google AI Studio API key (free)
1. Open <https://aistudio.google.com/apikey> and sign in with a Google account.
2. Click **Create API key**, then copy it. Keep it private.

## 4. Deploy on Streamlit Community Cloud
1. Go to <https://share.streamlit.io> and sign in with GitHub.
2. Click **Create app** > **Deploy a public app from GitHub**.
3. Repository: `your-username/etsy-product-studio` · Branch: `main` · **Main file path: `app.py`**.
4. Open **Advanced settings**: choose Python **3.12**, and paste your secret in the **Secrets** box:
   ```toml
   GEMINI_API_KEY = "paste-your-key-here"
   ```
5. Click **Deploy**. The first start takes several minutes because `packages.txt` installs LibreOffice and FFmpeg.

## 5. Run it on your own computer (optional)
```bash
git clone https://github.com/your-username/etsy-product-studio.git
cd etsy-product-studio
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # then edit it and paste your key
streamlit run app.py
```
Optional but recommended: install LibreOffice (real workbook previews + formula recalculation) and FFmpeg (installed automatically by `imageio-ffmpeg`).

## 6. Using the app
1. **Create product**: describe the product (niche, worksheets, theme, currency). Optionally upload a reference thumbnail and/or record a voice message, then press **Generate complete product**.
2. **Workbook**: review the worksheet list and the validation results, download the `.xlsx` and PDF guide.
3. **Thumbnails**: browse the gallery, download single PNGs or the ZIP.
4. **Video**: watch it, download it, or re-render with another length / with or without voice-over.
5. **AI editor**: type or speak a change, e.g. *"Change the theme to sage green"*, *"Add an inventory tracker"*, *"Set currency to euro"*, *"Remove the Expenses sheet"*. Everything is rebuilt consistently.

Theme, currency, rename and remove-sheet edits are handled locally and use **no AI tokens**.

## How correctness is checked
* The AI blueprint is validated with pydantic; unknown sheets, columns, lists or non-allowed functions are removed with a warning.
* Formulas use only functions that work in Excel, LibreOffice and Google Sheets. No macros.
* After building, the workbook is reopened and checked (sheets, named ranges, validations, tables, charts). With LibreOffice installed it is **recalculated headless** and scanned for formula errors.
  OpenPyXL itself never calculates formulas. Without LibreOffice, Excel calculates them when the file is opened, and the app tells you so.
* Every downloadable file is verified to exist and open before it is offered.

## Settings you can change (secrets or environment variables)
| Name | Purpose | Default |
|---|---|---|
| `GEMINI_API_KEY` | Google AI Studio key | required for AI features |
| `GEMINI_TEXT_MODEL` | Model for planning, vision and transcription | `gemini-3.8-flash` |
| `GEMINI_TTS_MODEL` | Optional Gemini voice-over model | blank = free gTTS voice |

If Google renames a model, set `GEMINI_TEXT_MODEL` in your secrets. The app also tries fallback models automatically.

## Limits and notes
* Uploads: images up to 5 MB, audio up to 10 MB. Prompt up to 4000 characters.
* Free Gemini keys have rate limits. If one is hit, the app shows a message and falls back to the offline builder.
* Voice-over uses the free gTTS service by default, which needs internet access.
* Thumbnails show the real workbook and use only facts from the blueprint; check the final text before you publish and write your own Etsy listing claims.
* Generated files are kept in `outputs/` (the six most recent runs). Streamlit Cloud storage is temporary, so download your files.
* Reference images are used only for colours and layout inspiration; the designs are original.
