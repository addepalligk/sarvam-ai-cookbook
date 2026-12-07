
import io
import json
import re

import requests
import streamlit as st
from pptx import Presentation

from presentation_utils import (
    split_bullet_points,
    translate_bullet_points,
)


# --------------------------------------------------
# App Configuration
# --------------------------------------------------

st.set_page_config(
    page_title="AI Presentation Architect",
    layout="wide",
)

CHAT_API_URL = "https://api.sarvam.ai/v1/chat/completions"
TRANSLATE_API_URL = "https://api.sarvam.ai/translate"

SUPPORTED_LANGUAGES = {
    "en-IN": "English",
    "hi-IN": "Hindi",
    "ta-IN": "Tamil",
    "te-IN": "Telugu",
    "bn-IN": "Bengali",
    "kn-IN": "Kannada",
    "mr-IN": "Marathi",
    "gu-IN": "Gujarati",
}


# --------------------------------------------------
# Generate English Presentation Content
# --------------------------------------------------

def generate_english_presentation(
    topic: str,
    api_key: str,
    slide_count: int,
) -> list[dict[str, str]]:
    """Generate and validate presentation content using Sarvam Chat API."""

    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    prompt = f"""
    You are an expert presentation content creator.

    Generate exactly {slide_count} slides for this topic:
    {topic}

    Return only a valid JSON array.

    Each object must contain:
    - title: A short slide title.
    - content: A string containing 3-4 bullet points,
      with each bullet point on a separate line.

    Do not include explanations outside the JSON array.
    """

    payload = {
        "model": "sarvam-105b",
        "max_tokens": 4000,
        "messages": [
            {
                "role": "user",
                "content": prompt,
            }
        ],
    }

    response = requests.post(
        CHAT_API_URL,
        headers=headers,
        json=payload,
        timeout=60,
    )

    response.raise_for_status()

    # Validate API response JSON
    try:
        response_data = response.json()
    except ValueError as exc:
        raise ValueError(
            "Chat API returned an invalid JSON response."
        ) from exc

    if not isinstance(response_data, dict):
        raise ValueError("Unexpected Chat API response format.")

    choices = response_data.get("choices")

    if not isinstance(choices, list) or not choices:
        raise ValueError("Chat API returned no completion choices.")

    first_choice = choices[0]

    if not isinstance(first_choice, dict):
        raise ValueError("Invalid completion choice format.")

    message = first_choice.get("message")

    if not isinstance(message, dict):
        raise ValueError("Chat API response is missing the message object.")

    response_text = message.get("content")

    if not isinstance(response_text, str) or not response_text.strip():
        raise ValueError("The model returned empty presentation content.")

    response_text = response_text.strip()

    # Remove Markdown code fences if present
    if response_text.startswith("```"):
        response_text = re.sub(
            r"^```(?:json)?\s*",
            "",
            response_text,
            count=1,
            flags=re.IGNORECASE,
        )

        response_text = re.sub(
            r"\s*```$",
            "",
            response_text,
        ).strip()

    # Parse generated JSON
    try:
        slides = json.loads(response_text)
    except json.JSONDecodeError as exc:
        raise ValueError(
            "The AI returned invalid presentation JSON. Please try again."
        ) from exc

    if not isinstance(slides, list):
        raise ValueError("Presentation response must be a JSON array.")

    if len(slides) != slide_count:
        raise ValueError(
            f"Expected {slide_count} slides, "
            f"but the AI generated {len(slides)}."
        )

    # Validate each slide
    for index, slide_data in enumerate(slides, start=1):

        if not isinstance(slide_data, dict):
            raise ValueError(
                f"Slide {index} has an invalid data format."
            )

        title = slide_data.get("title")
        content = slide_data.get("content")

        if not isinstance(title, str) or not title.strip():
            raise ValueError(
                f"Slide {index} is missing a valid title."
            )

        if not isinstance(content, str) or not content.strip():
            raise ValueError(
                f"Slide {index} is missing valid content."
            )

        # Normalise extracted fields
        slide_data["title"] = title.strip()
        slide_data["content"] = content.strip()

    return slides


# --------------------------------------------------
# Translate Content Using Sarvam Translate API
# --------------------------------------------------

def translate_content(
    text: str,
    target_lang: str,
    api_key: str,
) -> str:
    """Translate text and validate the API response."""

    if not isinstance(text, str):
        raise TypeError("Translation input must be a string.")

    if not text.strip() or target_lang == "en-IN":
        return text

    headers = {
        "api-subscription-key": api_key,
        "Content-Type": "application/json",
    }

    payload = {
        "input": text,
        "source_language_code": "en-IN",
        "target_language_code": target_lang,
    }

    response = requests.post(
        TRANSLATE_API_URL,
        headers=headers,
        json=payload,
        timeout=30,
    )

    response.raise_for_status()

    try:
        response_data = response.json()
    except ValueError as exc:
        raise ValueError(
            "Translation API returned invalid JSON."
        ) from exc

    if not isinstance(response_data, dict):
        raise ValueError("Unexpected Translation API response format.")

    translated_text = response_data.get("translated_text")

    if not isinstance(translated_text, str) or not translated_text.strip():
        raise ValueError(
            "Translation API returned empty or invalid translated text."
        )

    return translated_text.strip()


# --------------------------------------------------
# Create PowerPoint Presentation
# --------------------------------------------------

def create_powerpoint_presentation(
    slides: list[dict],
    topic: str,
    target_lang_name: str,
) -> io.BytesIO:
    """Create a PowerPoint with separate bullet paragraphs."""

    if not isinstance(slides, list):
        raise TypeError("Slides must be provided as a list.")

    prs = Presentation()

    # Title slide
    title_slide_layout = prs.slide_layouts[0]

    title_slide = prs.slides.add_slide(title_slide_layout)

    title_slide.shapes.title.text = topic

    title_slide.placeholders[1].text = (
        f"Generated by Sarvam AI in {target_lang_name}"
    )

    # Content slides
    for index, slide_data in enumerate(slides, start=1):

        if not isinstance(slide_data, dict):
            raise ValueError(f"Invalid data for slide {index}.")

        slide_title = slide_data.get("title")
        slide_content = slide_data.get("content")

        if not isinstance(slide_title, str):
            raise ValueError(f"Invalid title in slide {index}.")

        if isinstance(slide_content, str):

            content_points = split_bullet_points(slide_content)

        elif isinstance(slide_content, list):

            content_points = []

            for point in slide_content:

                if not isinstance(point, str):
                    raise ValueError(
                        f"Invalid bullet point in slide {index}."
                    )

                content_points.extend(
                    split_bullet_points(point)
                )

        else:
            raise ValueError(
                f"Invalid content format in slide {index}."
            )

        content_slide_layout = prs.slide_layouts[1]

        slide = prs.slides.add_slide(content_slide_layout)

        slide.shapes.title.text = slide_title

        text_frame = slide.placeholders[1].text_frame

        # Remove existing placeholder text
        text_frame.clear()
        text_frame.word_wrap = True

        # Create an individual PowerPoint paragraph for each bullet
        if not content_points:
            content_points = [""]

        for point_index, point in enumerate(content_points):

            if point_index == 0:
                paragraph = text_frame.paragraphs[0]
            else:
                paragraph = text_frame.add_paragraph()

            paragraph.text = point
            paragraph.level = 0

    # Save presentation into memory
    ppt_stream = io.BytesIO()

    prs.save(ppt_stream)

    ppt_stream.seek(0)

    return ppt_stream


# --------------------------------------------------
# Streamlit User Interface
# --------------------------------------------------

st.title("🤖 Multilingual AI Presentation Architect")

st.write(
    "Generate AI-powered PowerPoint presentations "
    "in multiple Indian languages."
)

if "stage" not in st.session_state:
    st.session_state.stage = "enter_details"


# --------------------------------------------------
# Step 1 - Input Details
# --------------------------------------------------

if st.session_state.stage == "enter_details":

    st.header("Step 1: Provide Presentation Details")

    api_key = st.text_input(
        "Enter your Sarvam AI API Key",
        type="password",
    )

    topic = st.text_input(
        "What is the topic of your presentation?"
    )

    language = st.selectbox(
        "Choose a language for the presentation",
        options=list(SUPPORTED_LANGUAGES.keys()),
        format_func=lambda code: SUPPORTED_LANGUAGES[code],
    )

    slide_count = st.slider(
        "How many slides?",
        min_value=2,
        max_value=10,
        value=5,
    )

    if st.button("Build My Presentation"):

        if not api_key.strip() or not topic.strip():

            st.warning(
                "Please provide both an API Key and a topic."
            )

        else:

            try:

                with st.spinner(
                    "The AI is creating your presentation..."
                ):

                    # Generate original English slides
                    st.info("Generating English presentation content...")

                    english_slides = generate_english_presentation(
                        topic.strip(),
                        api_key.strip(),
                        slide_count,
                    )

                    # Translate presentation topic
                    st.info(
                        f"Translating presentation into "
                        f"{SUPPORTED_LANGUAGES[language]}..."
                    )

                    translated_topic = translate_content(
                        topic.strip(),
                        language,
                        api_key.strip(),
                    )

                    translated_slides = []

                    # Translate titles and individual bullet points
                    for slide_index, slide_data in enumerate(
                        english_slides,
                        start=1,
                    ):

                        st.info(
                            f"Processing slide {slide_index} "
                            f"of {slide_count}..."
                        )

                        translated_title = translate_content(
                            slide_data["title"],
                            language,
                            api_key.strip(),
                        )

                        translated_bullets = translate_bullet_points(
                            slide_data["content"],
                            lambda point: translate_content(
                                point,
                                language,
                                api_key.strip(),
                            ),
                        )

                        translated_slides.append(
                            {
                                "title": translated_title,
                                "content": translated_bullets,
                            }
                        )

                    # Generate final PowerPoint
                    st.info("Building PowerPoint presentation...")

                    ppt_file_stream = create_powerpoint_presentation(
                        translated_slides,
                        translated_topic,
                        SUPPORTED_LANGUAGES[language],
                    )

                    # Save generated presentation
                    safe_topic = re.sub(
                        r"[^A-Za-z0-9_-]+",
                        "_",
                        topic.strip(),
                    ).strip("_")

                    st.session_state.ppt_file = ppt_file_stream

                    st.session_state.file_name = (
                        f"{safe_topic}_{language}.pptx"
                    )

                    st.session_state.stage = "download"

                    st.rerun()

            except requests.exceptions.Timeout:

                st.error(
                    "The API request timed out. "
                    "Please try again."
                )

            except requests.exceptions.RequestException as exc:

                st.error(
                    f"API request failed: {exc}"
                )

            except (ValueError, TypeError, KeyError, IndexError) as exc:

                st.error(
                    f"Unable to process the presentation: {exc}"
                )

            except Exception as exc:

                st.error(
                    f"An unexpected error occurred: {exc}"
                )


# --------------------------------------------------
# Step 2 - Download Presentation
# --------------------------------------------------

if st.session_state.stage == "download":

    st.header("Step 2: Download Your Presentation")

    st.balloons()

    st.success(
        "Your presentation has been generated successfully!"
    )

    st.download_button(
        label="Download Presentation (.pptx)",
        data=st.session_state.ppt_file,
        file_name=st.session_state.file_name,
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "presentationml.presentation"
        ),
    )

    if st.button("Start Over"):

        st.session_state.stage = "enter_details"

        st.session_state.pop("ppt_file", None)
        st.session_state.pop("file_name", None)

        st.rerun()
