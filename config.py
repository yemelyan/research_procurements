import os

# Optional local-only overrides.
# Create config.local.py (ignored by git) to store personal keys on your machine.
try:
    from config_local import (  # type: ignore
        FALLBACK_ANTHROPIC_API_KEY as LOCAL_FALLBACK_ANTHROPIC_API_KEY,
        FALLBACK_OPENAI_API_KEY as LOCAL_FALLBACK_OPENAI_API_KEY,
    )
except ImportError:
    LOCAL_FALLBACK_ANTHROPIC_API_KEY = ""
    LOCAL_FALLBACK_OPENAI_API_KEY = ""

# Anthropic keys/models
FALLBACK_ANTHROPIC_API_KEY = LOCAL_FALLBACK_ANTHROPIC_API_KEY
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY") or FALLBACK_ANTHROPIC_API_KEY
ANTHROPIC_MODEL = os.environ.get("ANTHROPIC_MODEL", "claude-haiku-4-5-20251001")

# OpenAI keys/models
FALLBACK_OPENAI_API_KEY = LOCAL_FALLBACK_OPENAI_API_KEY
OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY") or FALLBACK_OPENAI_API_KEY
OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4.1-mini")

# Provider-neutral limits
MAX_OUTPUT_TOKENS = int(os.environ.get("MAX_OUTPUT_TOKENS", "8192"))
MIN_SECONDS_BETWEEN_CALLS = float(os.environ.get("MIN_SECONDS_BETWEEN_CALLS", "1"))
MAX_INPUT_TOKENS_PER_CALL = int(os.environ.get("MAX_INPUT_TOKENS_PER_CALL", "4500"))

# Backward compatibility aliases (legacy code paths)
FALLBACK_API_KEY = FALLBACK_ANTHROPIC_API_KEY
API_KEY = ANTHROPIC_API_KEY
MODEL = ANTHROPIC_MODEL
MAX_TOKENS = MAX_OUTPUT_TOKENS
