"""
🎬 Guess the Movie Character — Streamlit + Gemini API

Deployable on Streamlit Community Cloud.

Key changes from the original:
- Gemini API is called explicitly through the official `google-genai` SDK.
- API key is read from Streamlit Secrets / environment variable first.
- Optional manual API-key entry is available for local testing.
- "Test Gemini API" button verifies the selected model before generating clues.
- Uses current stable Gemini model IDs.
- Fixes the original character-pool aliasing bug.
- Adds clearer error messages for API/auth/model problems.
- Keeps the PowerPoint export.
"""

import copy
import difflib
import json
import os
import random
import re
from io import BytesIO

import streamlit as st
from google import genai
from google.genai import types
from pydantic import BaseModel
from pptx import Presentation


# ---------------------------------------------------------------------------
# Page setup
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Guess the Movie Character",
    page_icon="🎬",
    layout="centered",
)

st.title("🎬 Guess the Movie Character")
st.caption(
    "Enter a movie, Gemini generates cryptic clues for memorable characters, "
    "and everyone else tries to guess who they are."
)


# ---------------------------------------------------------------------------
# Structured Gemini response schema
# ---------------------------------------------------------------------------
class Character(BaseModel):
    name: str
    role: str
    clues: list[str]
    emoji_clues: list[str]


class CastResponse(BaseModel):
    movie: str
    characters: list[Character]


# ---------------------------------------------------------------------------
# Gemini API configuration
# ---------------------------------------------------------------------------
SUPPORTED_MODELS = [
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
]


def get_secret_api_key() -> str:
    """Read GEMINI_API_KEY from Streamlit Secrets or environment."""
    try:
        value = st.secrets.get("GEMINI_API_KEY", "")
        if value:
            return str(value).strip()
    except Exception:
        # st.secrets can fail when no secrets.toml exists locally.
        pass

    return os.getenv("GEMINI_API_KEY", "").strip()


def get_api_key(manual_key: str = "") -> str:
    """Secrets/environment take priority; manual key is a local fallback."""
    return get_secret_api_key() or manual_key.strip()


@st.cache_resource(show_spinner=False)
def create_gemini_client(api_key: str):
    """Create and cache the official Gemini API client for this API key."""
    if not api_key:
        return None
    return genai.Client(api_key=api_key)


def test_gemini_api(api_key: str, selected_model: str) -> str:
    """Explicitly call Gemini and return a small health-check response."""
    if not api_key:
        raise ValueError(
            "No Gemini API key found. Add GEMINI_API_KEY in Streamlit Secrets "
            "or enter a key in the sidebar."
        )

    client = create_gemini_client(api_key)

    # Explicit Gemini API model lookup.
    model_info = client.models.get(model=selected_model)

    # Explicit Gemini API content-generation call.
    response = client.models.generate_content(
        model=selected_model,
        contents="Reply with exactly: GEMINI API OK",
    )

    text = (response.text or "").strip()
    model_name = getattr(model_info, "name", selected_model)
    return f"{text or 'Gemini responded successfully'} — {model_name}"


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("⚙️ Settings")

    secret_key_available = bool(get_secret_api_key())

    if secret_key_available:
        st.success("Gemini API key loaded from Streamlit Secrets.")
        manual_api_key = ""
    else:
        manual_api_key = st.text_input(
            "Gemini API Key",
            type="password",
            help="Local fallback. For Streamlit Cloud, use GEMINI_API_KEY in Secrets.",
        )

    model = st.selectbox(
        "Gemini model",
        SUPPORTED_MODELS,
        index=0,
        help="Use a current stable Gemini model.",
    )

    if st.button("🔌 Test Gemini API", use_container_width=True):
        key = get_api_key(manual_api_key)
        with st.spinner("Calling Gemini API..."):
            try:
                result = test_gemini_api(key, model)
                st.success(result)
            except Exception as exc:
                st.error(f"Gemini API test failed: {exc}")

    st.divider()

    clue_language = st.selectbox(
        "Clue language",
        ["English", "Telugu"],
        index=0,
    )

    cast_size = st.slider(
        "Characters to include",
        min_value=3,
        max_value=8,
        value=5,
    )

    max_guesses = st.number_input(
        "Max guesses allowed",
        min_value=1,
        max_value=10,
        value=5,
    )

    default_clues_shown = st.slider(
        "Clues revealed by default",
        min_value=1,
        max_value=5,
        value=2,
    )

    st.divider()

    if st.button("🔄 New Game", use_container_width=True):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()


# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------
DEFAULTS = {
    "movie_name": "",
    "all_characters": [],
    "character_pool": [],
    "used_characters": [],
    "character_name": "",
    "character_role": "",
    "clues": [],
    "emoji_clues": [],
    "clues_revealed": 0,
    "guess_count": 0,
    "solved": False,
    "gave_up": False,
    "round_recorded": False,
    "history": [],
}

for key, value in DEFAULTS.items():
    st.session_state.setdefault(key, copy.deepcopy(value))


# ---------------------------------------------------------------------------
# Game helpers
# ---------------------------------------------------------------------------
def start_next_character() -> None:
    """Start a random unused character."""
    pool = st.session_state.character_pool

    if not pool:
        return

    character = pool.pop(random.randrange(len(pool)))

    st.session_state.character_name = character["name"]
    st.session_state.character_role = character.get("role", "")
    st.session_state.clues = list(character.get("clues", []))
    st.session_state.emoji_clues = list(character.get("emoji_clues", []))
    st.session_state.clues_revealed = min(
        default_clues_shown,
        len(st.session_state.clues),
    )
    st.session_state.guess_count = 0
    st.session_state.solved = False
    st.session_state.gave_up = False
    st.session_state.round_recorded = False
    st.session_state.history = []


def normalize(value: str) -> str:
    return re.sub(r"[^a-z0-9 ]", "", value.lower()).strip()


def check_guess(guess: str, answer: str) -> bool:
    """Exact, token, or typo-tolerant matching."""
    g = normalize(guess)
    a = normalize(answer)

    if not g:
        return False

    if g == a:
        return True

    if g in a.split():
        return True

    return difflib.SequenceMatcher(None, g, a).ratio() >= 0.82


# ---------------------------------------------------------------------------
# Explicit Gemini clue-generation call
# ---------------------------------------------------------------------------
def generate_cast_clues(
    movie_name: str,
    language: str,
    cast_size: int,
    api_key: str,
    selected_model: str,
) -> dict:
    """Call Gemini API explicitly and return structured cast/clue data."""
    if not api_key:
        raise ValueError(
            "Gemini API key is missing. Add GEMINI_API_KEY to Streamlit "
            "Secrets or enter it in the sidebar."
        )

    client = create_gemini_client(api_key)

    if language == "Telugu":
        language_instruction = (
            "Write all clue text in Telugu script. Keep character names in "
            "Latin/English script for easy guessing."
        )
    else:
        language_instruction = "Write all clue text in English."

    system_prompt = f"""
You are the game master for a party game called "Guess the Movie Character".

Given a movie title, choose exactly {cast_size} distinct memorable characters
who genuinely appear in that movie.

Role diversity rules:
- Include at most one Hero and at most one Heroine.
- Prefer the remaining characters from Villain, Mentor, Father/Mother,
  Rival, Friend, Comic relief, Sibling, Henchman, or other memorable
  supporting roles.
- Never use the real actor's name as the character name.
- Use the character's in-movie name.

For every character:
- Return exactly 5 clues.
- Clues must progress from vague/cryptic to more revealing.
- Never directly reveal the character name, actor name, or movie title.
- Each clue should be one short sentence.
- Avoid generic clues that could fit almost any movie character.
- Make clues useful for a live party game.
- Also create exactly 5 parallel emoji clues. Each emoji clue should convey
  roughly the same hint as its text clue while remaining cryptic.
- Use a short role label such as Hero, Heroine, Villain, Mentor, Supporting,
  Rival, Friend, Comic relief, etc.

Language:
{language_instruction}

Return only data matching the provided response schema.
"""

    # This is the actual Gemini API call.
    response = client.models.generate_content(
        model=selected_model,
        contents=f"Movie: {movie_name}",
        config=types.GenerateContentConfig(
            system_instruction=system_prompt,
            response_mime_type="application/json",
            response_schema=CastResponse,
        ),
    )

    parsed = getattr(response, "parsed", None)

    if isinstance(parsed, CastResponse):
        data = parsed.model_dump()
    else:
        raw = (response.text or "").strip()
        raw = re.sub(r"^```(?:json)?\s*", "", raw)
        raw = re.sub(r"\s*```$", "", raw)

        try:
            data = json.loads(raw)
        except json.JSONDecodeError as exc:
            raise ValueError(
                "Gemini returned invalid structured data. Try again or "
                "switch to another Gemini model."
            ) from exc

    characters = []

    for character in data.get("characters", []):
        name = str(character.get("name", "")).strip()
        role = str(character.get("role", "")).strip()
        clues = [str(x).strip() for x in character.get("clues", []) if str(x).strip()]
        emojis = [
            str(x).strip()
            for x in (character.get("emoji_clues") or [])
            if str(x).strip()
        ]

        if not name or len(clues) < 5:
            continue

        clues = clues[:5]
        emojis = (emojis + [""] * 5)[:5]

        characters.append(
            {
                "name": name,
                "role": role,
                "clues": clues,
                "emoji_clues": emojis,
            }
        )

    # Remove duplicate character names.
    unique = []
    seen = set()

    for character in characters:
        key = normalize(character["name"])
        if key and key not in seen:
            seen.add(key)
            unique.append(character)

    # Safety net for role diversity.
    leads = []
    others = []
    seen_leads = set()

    for character in unique:
        role = character["role"].lower().strip()

        if role in {"hero", "heroine"}:
            if role not in seen_leads:
                leads.append(character)
                seen_leads.add(role)
        else:
            others.append(character)

    characters = leads + others
    random.shuffle(characters)

    if not characters:
        raise ValueError(
            "Gemini did not return usable character data for this movie. "
            "Try a more specific movie title."
        )

    return {
        "movie": data.get("movie") or movie_name,
        "characters": characters,
    }


# ---------------------------------------------------------------------------
# PowerPoint export
# ---------------------------------------------------------------------------
def build_pptx(
    movie_name: str,
    characters: list[dict],
    clues_shown: int = 2,
) -> BytesIO:
    prs = Presentation()

    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = "🎬 Guess the Movie Character"
    title_slide.placeholders[1].text = movie_name

    for character in characters:
        name = character.get("name", "???")
        role = character.get("role", "")
        clues = character.get("clues", [])
        emoji_clues = character.get("emoji_clues", [])
        shown = min(clues_shown, len(clues))

        # Guess slide
        guess_slide = prs.slides.add_slide(prs.slide_layouts[1])
        guess_slide.shapes.title.text = (
            f"Who am I? ({role})" if role else "Who am I?"
        )

        tf = guess_slide.placeholders[1].text_frame
        tf.clear()

        for i in range(shown):
            paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            paragraph.text = f"{i + 1}. {clues[i]}"

            if i < len(emoji_clues) and emoji_clues[i]:
                emoji_para = tf.add_paragraph()
                emoji_para.text = emoji_clues[i]
                emoji_para.level = 1

        notes_lines = []
        for i, clue in enumerate(clues):
            emoji = emoji_clues[i] if i < len(emoji_clues) else ""
            notes_lines.append(f"Clue {i + 1}: {clue} | {emoji}")

        guess_slide.notes_slide.notes_text_frame.text = "\n".join(notes_lines)

        # Answer slide
        answer_slide = prs.slides.add_slide(prs.slide_layouts[1])
        answer_slide.shapes.title.text = "Answer"

        tf2 = answer_slide.placeholders[1].text_frame
        tf2.clear()
        tf2.text = f"{name}" + (f" — {role}" if role else "")

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output


# ---------------------------------------------------------------------------
# Step 1 — movie entry
# ---------------------------------------------------------------------------
if not st.session_state.clues:
    st.subheader("Step 1 — Host: enter a movie")

    movie_input = st.text_input(
        "Movie name",
        placeholder="e.g. Baahubali, RRR, Inception",
    )

    active_api_key = get_api_key(manual_api_key)

    if not active_api_key:
        st.info(
            "Add GEMINI_API_KEY in Streamlit Secrets, or enter your key "
            "in the sidebar for local testing."
        )

    disabled = not (active_api_key and movie_input.strip())

    if st.button(
        "✨ Generate Clues with Gemini",
        disabled=disabled,
        type="primary",
        use_container_width=True,
    ):
        with st.spinner("Calling Gemini API and generating clues..."):
            try:
                result = generate_cast_clues(
                    movie_name=movie_input.strip(),
                    language=clue_language,
                    cast_size=cast_size,
                    api_key=active_api_key,
                    selected_model=model,
                )

                st.session_state.movie_name = result["movie"]
                st.session_state.all_characters = copy.deepcopy(
                    result["characters"]
                )

                # IMPORTANT: copy the list so popping from the pool does not
                # mutate all_characters used by the PowerPoint export.
                st.session_state.character_pool = copy.deepcopy(
                    result["characters"]
                )

                st.session_state.used_characters = []

                start_next_character()
                st.rerun()

            except Exception as exc:
                st.error(f"Gemini request failed: {exc}")

# ---------------------------------------------------------------------------
# Step 2 — guessing round
# ---------------------------------------------------------------------------
else:
    st.subheader("Step 2 — Guess the character!")

    total_cast = len(st.session_state.all_characters)
    played = len(st.session_state.used_characters) + 1

    st.caption(
        f"Movie hidden from guessers 🤫 • Character {played}/{total_cast} • "
        f"{st.session_state.clues_revealed}/5 clues revealed"
    )

    # PowerPoint export
    if st.session_state.all_characters:
        try:
            pptx_buf = build_pptx(
                st.session_state.movie_name,
                st.session_state.all_characters,
                clues_shown=default_clues_shown,
            )

            safe_name = re.sub(
                r"[^A-Za-z0-9]+",
                "_",
                st.session_state.movie_name,
            ).strip("_") or "movie"

            st.download_button(
                "📥 Download full game as PowerPoint",
                data=pptx_buf.getvalue(),
                file_name=f"{safe_name}_guess_game.pptx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "presentationml.presentation"
                ),
                use_container_width=True,
            )
        except Exception as exc:
            st.error(f"PowerPoint export failed: {exc}")

    # Visible clues
    for i in range(st.session_state.clues_revealed):
        st.markdown(
            f"**Clue {i + 1}:** {st.session_state.clues[i]}"
        )

        if (
            i < len(st.session_state.emoji_clues)
            and st.session_state.emoji_clues[i]
        ):
            st.markdown(
                f"*Emoji clue:* {st.session_state.emoji_clues[i]}"
            )

    # Guess input
    if not st.session_state.solved and not st.session_state.gave_up:
        if clue_language == "Telugu":
            st.caption(
                "Type the character's name using English/Latin letters."
            )

        col1, col2 = st.columns([3, 1])

        with col1:
            guess = st.text_input(
                "Your guess",
                key="guess_box",
                placeholder="Character name",
            )

        with col2:
            st.write("")
            st.write("")
            submit = st.button("Submit", use_container_width=True)

        if submit and guess.strip():
            st.session_state.guess_count += 1

            correct = check_guess(
                guess,
                st.session_state.character_name,
            )

            st.session_state.history.append((guess, correct))

            if correct:
                st.session_state.solved = True
                st.rerun()

            if (
                st.session_state.clues_revealed < 5
                and st.session_state.guess_count < max_guesses
            ):
                st.session_state.clues_revealed += 1
                st.rerun()

            if st.session_state.guess_count >= max_guesses:
                st.session_state.gave_up = True
                st.rerun()

    # Result
    if st.session_state.solved:
        role = (
            f" ({st.session_state.character_role})"
            if st.session_state.character_role
            else ""
        )

        st.success(
            f"🎉 Correct! The character was "
            f"**{st.session_state.character_name}**{role}."
        )
        st.balloons()

    if st.session_state.gave_up:
        role = (
            f" ({st.session_state.character_role})"
            if st.session_state.character_role
            else ""
        )

        st.error(
            f"Out of guesses! The character was "
            f"**{st.session_state.character_name}**{role}."
        )

    # Next round
    if st.session_state.solved or st.session_state.gave_up:
        if not st.session_state.round_recorded:
            st.session_state.used_characters.append(
                (
                    st.session_state.character_name,
                    st.session_state.solved,
                )
            )
            st.session_state.round_recorded = True

        col1, col2 = st.columns(2)

        with col1:
            if st.session_state.character_pool:
                if st.button(
                    "➡️ Next Character",
                    type="primary",
                    use_container_width=True,
                ):
                    start_next_character()
                    st.rerun()
            else:
                st.caption("🎬 Whole cast completed!")

        with col2:
            if st.button(
                "🎬 New Movie",
                use_container_width=True,
            ):
                for key in DEFAULTS:
                    del st.session_state[key]
                st.rerun()

    # Played characters
    if st.session_state.used_characters:
        with st.expander("Characters played"):
            for name, solved in st.session_state.used_characters:
                st.write(("✅ " if solved else "❌ ") + name)

    # Guess history
    if st.session_state.history:
        with st.expander("Guess history"):
            for guess, correct in st.session_state.history:
                st.write(("✅ " if correct else "❌ ") + guess)
