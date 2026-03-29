"""
config.py — Centralized configuration for the Interview Practice App.

This file contains configuration values and helper functions that are reused
across the app.

In practice, this means:
- API keys and environment variables
- model names and pricing
- dropdown option values for difficulty, persona, and domain
- small utility functions for estimating cost and token usage

Why keep this in a separate file?
Because it is cleaner to separate:
- UI code (app.py)
- configuration and constants (config.py)
- security logic (security.py)
- LLM chains and app logic (chains.py)

That makes the project easier to maintain and understand.
"""

# =============================================================================
# Imports
# =============================================================================

# os is used to read environment variables such as API keys
import os

# Tuple is imported from typing.
# In this file it is currently not used, but it may have been added in advance
# or kept from an earlier version of the code.
from typing import Tuple

# load_dotenv lets us load variables from a local .env file into the environment
# so that os.getenv(...) can read them.
from dotenv import load_dotenv


# =============================================================================
# Load environment variables
# =============================================================================

# This reads the .env file, if present, and loads its variables into the process.
# Example:
# OPENAI_API_KEY=xxxx
# TURN_USERNAME=xxxx
# TURN_CREDENTIAL=xxxx
load_dotenv()

# Read the OpenAI API key from the environment.
# This is used elsewhere in the project to authenticate OpenAI API calls.
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")

# Default temperature for LLM calls.
# A lower temperature usually means more stable / less random outputs.
# 0.2 is a fairly conservative setting.
DEFAULT_TEMPERATURE = 0.2

# TURN credentials are used for WebRTC microphone streaming.
# If they are missing, the app can still work, but microphone access may fail
# on some networks or browser/network combinations.
TURN_USERNAME = os.getenv("TURN_USERNAME", "")
TURN_CREDENTIAL = os.getenv("TURN_CREDENTIAL", "")


# =============================================================================
# Model catalogue
# =============================================================================
# This section defines:
# 1. User-friendly labels shown in the UI
# 2. The actual OpenAI model IDs used in API calls
#
# The reason for this mapping is that UI labels should be readable for users,
# while the backend needs exact model IDs.

MODEL_LABEL_TO_ID = {
    "GPT-4.1": "gpt-4.1",
    "GPT-4.1 mini": "gpt-4.1-mini",
    "GPT-4.1 nano": "gpt-4.1-nano",
    "GPT-4o": "gpt-4o",
    "GPT-4o mini": "gpt-4o-mini",
}

# Pricing table for text models.
#
# The units are:
# dollars per 1 million input tokens
# dollars per 1 million output tokens
#
# This is used only for approximate cost estimation inside the app.
# It does not affect billing itself. Real billing happens on the provider side.
MODEL_PRICING = {
    "gpt-4.1": {"input_per_million": 2.00, "output_per_million": 8.00},
    "gpt-4.1-mini": {"input_per_million": 0.40, "output_per_million": 1.60},
    "gpt-4.1-nano": {"input_per_million": 0.10, "output_per_million": 0.40},
    "gpt-4o": {"input_per_million": 2.50, "output_per_million": 10.00},
    "gpt-4o-mini": {"input_per_million": 0.15, "output_per_million": 0.60},
}

# Pricing table for transcription models.
#
# The units are:
# dollars per audio minute
#
# This is again only an approximate app-side estimate.
TRANSCRIPTION_PRICING_PER_MIN = {
    "gpt-4o-transcribe": 0.006,
    "gpt-4o-mini-transcribe": 0.003,
}


# =============================================================================
# Difficulty levels
# =============================================================================
# These values are used in the UI dropdown and later inserted into prompts.
#
# The dictionary key is what the user sees.
# The dictionary value is the instruction text that can be added to the prompt.
#
# For "Mixed (all levels)", the value is an empty string, which means:
# do not constrain the question generation by difficulty.

DIFFICULTY_LEVELS = {
    "Mixed (all levels)": "",
    "Easy": (
        "Generate only EASY difficulty questions. "
        "Focus on straightforward scenarios and common situations."
    ),
    "Medium": (
        "Generate only MEDIUM difficulty questions. "
        "Expect nuanced scenarios with some complexity."
    ),
    "Hard": (
        "Generate only HARD difficulty questions. "
        "Focus on complex, high-stakes, ambiguous, or leadership-level scenarios."
    ),
}


# =============================================================================
# Interviewer personas
# =============================================================================
# These are optional styles/personas for the interviewer.
#
# They influence how questions are generated and/or how the mock interviewer behaves.
#
# Again:
# - key   -> what the user sees in the dropdown
# - value -> instruction text passed into prompts

INTERVIEWER_PERSONAS = {
    "Neutral (default)": "",

    "Strict / challenging": (
        "You are a strict and demanding interviewer. "
        "Push back on vague answers, ask pointed follow-ups, "
        "and set a high bar. Be professional but tough."
    ),

    "Friendly / supportive": (
        "You are a warm and encouraging interviewer. "
        "Help the candidate feel at ease, acknowledge their efforts, "
        "and offer constructive guidance. Still be honest about weaknesses."
    ),

    "Technical / detail-oriented": (
        "You are a technically rigorous interviewer. "
        "Probe for specific metrics, technologies, methodologies, "
        "and implementation details. Superficial answers score low."
    ),
}


# =============================================================================
# Domain-specific context
# =============================================================================
# These are optional domain instructions that help the generated questions feel
# more relevant to a specific field.
#
# Example:
# If the user selects "Data Science / ML", the prompt can ask for questions
# involving model development, A/B testing, feature engineering, etc.
#
# As before:
# - key   -> shown in UI
# - value -> prompt instruction text

DOMAIN_CONTEXTS = {
    "General": "",

    "IT / Software Engineering": (
        "Focus on software development practices, system design, debugging, "
        "agile methodology, CI/CD, code reviews, and technical leadership. "
        "Questions should reference real engineering scenarios."
    ),

    "Data Science / ML": (
        "Focus on data analysis, machine learning model development, "
        "A/B testing, feature engineering, stakeholder communication, "
        "and translating business problems into data solutions."
    ),

    "Finance / Banking": (
        "Focus on financial analysis, risk assessment, regulatory compliance, "
        "client management, deal execution, and quantitative reasoning. "
        "Questions should reference financial scenarios and market situations."
    ),

    "HR / People Operations": (
        "Focus on talent acquisition, employee engagement, conflict resolution, "
        "organizational development, diversity and inclusion, and labor law compliance."
    ),

    "Marketing / Communications": (
        "Focus on campaign strategy, brand management, content creation, "
        "analytics and ROI measurement, stakeholder communication, "
        "and cross-functional collaboration."
    ),

    "Consulting / Strategy": (
        "Focus on problem structuring, hypothesis-driven analysis, "
        "client engagement, presentation skills, and case-study reasoning. "
        "Questions should test structured thinking."
    ),
}


# =============================================================================
# Cost estimation helpers
# =============================================================================
# These helper functions are simple approximations used in the UI.
#
# Important:
# These are not exact billing calculations.
# They are rough estimates so the user can get a sense of API cost.


def rough_token_estimate(*texts: str) -> int:
    """
    Roughly estimate token count from one or more text strings.

    Why is this only rough?
    Because real tokenization depends on the model tokenizer, and tokens are
    not exactly the same as characters or words.

    A common approximation is:
    about 1 token ≈ 4 characters in English text

    Parameters
    ----------
    *texts : str
        Any number of text strings.

    Returns
    -------
    int
        Approximate token count, with a minimum of 1.
    """
    total_chars = sum(len(t) for t in texts if t)
    return max(1, total_chars // 4)


def estimate_llm_cost(model_name: str, input_tokens: int, output_tokens: int) -> float:
    """
    Estimate the cost of one text-model LLM call.

    The function uses:
    - the model name
    - estimated number of input tokens
    - estimated number of output tokens

    It then applies the pricing table defined above.

    Parameters
    ----------
    model_name : str
        Actual model ID, for example "gpt-4.1-mini"

    input_tokens : int
        Estimated number of input tokens

    output_tokens : int
        Estimated number of output tokens

    Returns
    -------
    float
        Estimated cost in dollars
    """
    pricing = MODEL_PRICING.get(model_name)

    # If the model is unknown, return 0 instead of crashing
    if not pricing:
        return 0.0

    input_cost = (input_tokens / 1_000_000) * pricing["input_per_million"]
    output_cost = (output_tokens / 1_000_000) * pricing["output_per_million"]

    return input_cost + output_cost


def estimate_audio_minutes_from_bytes(audio_bytes: bytes) -> float:
    """
    Very rough estimate of audio duration from audio byte length.

    This uses a simplified bytes-per-second estimate.
    It is not exact, because true audio duration depends on format details
    such as bitrate, channels, and encoding.

    Parameters
    ----------
    audio_bytes : bytes
        Raw audio bytes

    Returns
    -------
    float
        Approximate audio length in minutes
    """
    if not audio_bytes:
        return 0.0

    # This is a simple estimate, not a precise WAV parser.
    bytes_per_second_estimate = 16000

    return len(audio_bytes) / bytes_per_second_estimate / 60


def estimate_transcription_cost(model_name: str, audio_bytes: bytes) -> float:
    """
    Estimate the cost of transcribing an audio recording.

    It first estimates the audio duration in minutes, then multiplies that
    by the model's per-minute pricing.

    Parameters
    ----------
    model_name : str
        Name of the transcription model

    audio_bytes : bytes
        Raw audio bytes

    Returns
    -------
    float
        Estimated transcription cost in dollars
    """
    minutes = estimate_audio_minutes_from_bytes(audio_bytes)

    # If the model is not in the pricing table, default to 0.003 dollars/min
    return minutes * TRANSCRIPTION_PRICING_PER_MIN.get(model_name, 0.003)