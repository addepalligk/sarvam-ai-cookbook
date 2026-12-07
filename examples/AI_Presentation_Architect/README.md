# AI Presentation Architect

This project is a web-based application built with Streamlit that uses Sarvam AI's language models to automatically generate multilingual PowerPoint presentations from a single topic.

Users can input a topic, choose a target language from a list of supported Indian languages, and receive a downloadable `.pptx` file containing AI-generated slides with translated content.

## Features

- **Interactive Web UI:** A user-friendly interface built with Streamlit.
- **AI-Powered Content Generation:** Uses Sarvam's Chat API to generate relevant titles and bullet points for each slide.
- **Multilingual Translation:** Leverages Sarvam's Translate API to translate the presentation content into 8 supported languages.
- **Automated PowerPoint Creation:** Uses the `python-pptx` library to dynamically build a downloadable `.pptx` file.

## ⚙️ How to Run

### 1. Prerequisites

- Python 3.9+
- A Sarvam AI API Key (get one from the [Sarvam AI Dashboard](https://dashboard.sarvam.ai/))

### 2. Installation

Clone the repository and install the necessary dependencies.

```bash
pip install -r requirements.txt
