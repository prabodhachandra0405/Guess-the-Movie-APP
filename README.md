# 🎬 Guess the Movie Character — Revised

This is the revised version of the uploaded Streamlit + Gemini movie-character game.

## What was corrected

1. **Explicit Gemini API call**
   - The app uses the official `google-genai` Python SDK.
   - `client.models.generate_content(...)` is the actual Gemini API call.
   - A **🔌 Test Gemini API** button was added to verify authentication/model access before starting the game.

2. **Streamlit Cloud deployment**
   - The app first looks for `GEMINI_API_KEY` in Streamlit Secrets.
   - A manual API-key field remains as a local fallback.
   - No API key is stored in the GitHub repository.

3. **Fixed an important original bug**
   - The original code assigned the same list object to `all_characters` and `character_pool`.
   - Popping a character from the pool could therefore also remove it from the full cast used for PowerPoint export.
   - The revised version uses `copy.deepcopy()`.

4. **Current Gemini model IDs**
   - `gemini-3.6-flash`
   - `gemini-3.5-flash-lite`
   - `gemini-2.5-flash`
   - `gemini-2.5-flash-lite`

5. **Better error handling**
   - Missing API key
   - Invalid Gemini structured output
   - Model/API errors
   - PowerPoint export errors

## Project structure

```text
guess_the_movie_game/
│
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
└── .streamlit/
    └── secrets.toml.example
```

## 1. Local setup

```bash
pip install -r requirements.txt
streamlit run app.py
```

For local secrets, copy:

```text
.streamlit/secrets.toml.example
```

to:

```text
.streamlit/secrets.toml
```

and put your Gemini key in it:

```toml
GEMINI_API_KEY = "YOUR_GEMINI_API_KEY"
```

Do **not** commit `secrets.toml`.

## 2. GitHub

Push these files to your GitHub repository:

```text
app.py
requirements.txt
README.md
.gitignore
.streamlit/secrets.toml.example
```

Do NOT push:

```text
.streamlit/secrets.toml
```

## 3. Streamlit Community Cloud

Open your existing Streamlit app settings.

Go to:

**Settings → Secrets**

Paste:

```toml
GEMINI_API_KEY = "YOUR_GEMINI_API_KEY"
```

Save/reboot the app.

Then the application automatically uses the key from Streamlit Secrets.

## 4. Test Gemini explicitly

Open the app.

In the left sidebar:

1. Select the Gemini model.
2. Click **🔌 Test Gemini API**.
3. You should see a response similar to:

```text
GEMINI API OK — models/...
```

Then enter the movie name and click:

**✨ Generate Clues with Gemini**

## 5. How the API flow works

```text
Streamlit
   ↓
GEMINI_API_KEY from st.secrets
   ↓
genai.Client(api_key=...)
   ↓
client.models.get(...)
   ↓
client.models.generate_content(...)
   ↓
Structured CastResponse
   ↓
Game rounds
```

## Important

Never put the actual Gemini API key inside `app.py`, `README.md`, or GitHub.

Use Streamlit Secrets for the deployed application.
