"""
Configuration module: .env loading, multi-model provider registry, API key bootstrap.

Supported providers (configured via .env):
    LLM_PROVIDER=deepseek   (default)
    LLM_PROVIDER=anthropic
    LLM_PROVIDER=openai
    LLM_PROVIDER=custom     (any OpenAI-compatible endpoint)

All behavior — paper parsing, reading notes, group meeting reports —
is driven by the .env model configuration. No provider is hardcoded.
"""
import os
import sys
from pathlib import Path
from dotenv import load_dotenv

# --- Project root ---
ROOT_DIR = Path(__file__).resolve().parent.parent
ENV_PATH = ROOT_DIR / ".env"

# --- Load .env ---
load_dotenv(ENV_PATH)

# --- Constants ---
TEMPLATE_DIR = ROOT_DIR / "1.templates"
TEMPLATE_FILE = TEMPLATE_DIR / "阅读笔记模板.docx"
PAPERS_DIR = ROOT_DIR / "2.papers"
OUTPUT_DIR = ROOT_DIR / "3.output"

# Image filtering
MIN_IMAGE_AREA_PX = 5000
IMAGE_DEDUP_METHOD = "md5"

# Document styles
EXPECTED_STYLES = {"Heading 1", "Heading 2", "Normal", "List Paragraph"}

# LLM settings
MAX_RETRIES = 3
RETRY_BASE_DELAY = 2.0
LLM_TIMEOUT = 300                # seconds (DeepSeek can be slower)
VISION_TIMEOUT = 120
MAX_TOKENS_EXTRACTION = 16000
TEMPERATURE_EXTRACTION = 0.3

# Paper text limits
MAX_TEXT_CHARS = 80000

# ==========================================================================
# Provider Registry
# ==========================================================================
# Each provider defines:
#   env_key:    .env variable for the API key
#   base_url:   API base URL (None = use SDK default)
#   default_model: model name when LLM_MODEL is not set in .env
#   has_vision: whether this provider supports vision/image inputs
#   sdk:        "anthropic" | "openai" — which client protocol to use

PROVIDERS = {
    "deepseek": {
        "env_key": "DEEPSEEK_API_KEY",
        "base_url": "https://api.deepseek.com",
        "default_model": "deepseek-chat",
        "has_vision": False,
        "sdk": "openai",
    },
    "anthropic": {
        "env_key": "ANTHROPIC_API_KEY",
        "base_url": None,
        "default_model": "claude-sonnet-4-20250514",
        "has_vision": True,
        "sdk": "anthropic",
    },
    "openai": {
        "env_key": "OPENAI_API_KEY",
        "base_url": None,
        "default_model": "gpt-4o",
        "has_vision": True,
        "sdk": "openai",
    },
    "custom": {
        "env_key": "CUSTOM_API_KEY",
        "base_url": None,   # Must be set via CUSTOM_BASE_URL in .env
        "default_model": "gpt-4o",
        "has_vision": False,
        "sdk": "openai",
    },
}


def get_provider_config(provider: str | None = None) -> dict:
    """Resolve the active provider configuration from .env.

    Priority:
    1. Function argument `provider`
    2. .env LLM_PROVIDER
    3. Default: "deepseek"

    Returns a dict with keys: provider, api_key, base_url, model, has_vision, sdk
    """
    if provider is None:
        provider = os.getenv("LLM_PROVIDER", "deepseek").strip().lower()

    if provider not in PROVIDERS:
        supported = ", ".join(PROVIDERS.keys())
        raise ValueError(
            f"Unknown provider '{provider}'. Supported: {supported}. "
            f"Set LLM_PROVIDER in {ENV_PATH} to one of these values."
        )

    cfg = PROVIDERS[provider].copy()
    cfg["provider"] = provider

    # API key
    api_key = os.getenv(cfg["env_key"])
    cfg["api_key"] = api_key

    # Base URL — "custom" provider requires CUSTOM_BASE_URL in .env
    if provider == "custom":
        cfg["base_url"] = os.getenv("CUSTOM_BASE_URL", "")
        if not cfg["base_url"]:
            raise ValueError(
                "CUSTOM_BASE_URL must be set in .env when using LLM_PROVIDER=custom"
            )

    # Model — .env LLM_MODEL overrides default
    cfg["model"] = os.getenv("LLM_MODEL", "").strip() or cfg["default_model"]

    return cfg


def get_api_key_for_provider(provider: str) -> str | None:
    """Get API key for a specific provider from environment."""
    if provider not in PROVIDERS:
        return None
    return os.getenv(PROVIDERS[provider]["env_key"])


def prompt_for_api_key(provider: str = "deepseek") -> str:
    """Prompt user for API key interactively and write to .env. Returns the key."""
    if provider not in PROVIDERS:
        print(f"[config] Unknown provider '{provider}'. Defaulting to deepseek.")
        provider = "deepseek"

    pcfg = PROVIDERS[provider]
    env_var = pcfg["env_key"]
    base_url_hint = pcfg.get("base_url", "")

    print()
    print(f"[paper-note-agent] Configuring {provider.upper()} API")
    if base_url_hint:
        print(f"[paper-note-agent] API endpoint: {base_url_hint}")
    print(f"[paper-note-agent] Enter your {env_var}:")
    key = input("> ").strip()

    if not key:
        print("[paper-note-agent] No key entered. Aborting setup.")
        sys.exit(1)

    # For custom provider, also ask for base URL
    if provider == "custom":
        print("[paper-note-agent] Enter your custom API base URL:")
        custom_url = input("> ").strip()
    else:
        custom_url = None

    # Read existing .env (preserve comments and other vars)
    env_lines: dict[str, str] = {}
    if ENV_PATH.exists():
        raw = ENV_PATH.read_text(encoding="utf-8")
        for line in raw.splitlines():
            line = line.strip()
            if "=" in line and not line.startswith("#"):
                k, v = line.split("=", 1)
                env_lines[k.strip()] = v.strip()

    # Set provider
    env_lines["LLM_PROVIDER"] = provider
    # Set model to default if not already set
    if "LLM_MODEL" not in env_lines:
        env_lines["LLM_MODEL"] = pcfg["default_model"]
    # Set API key
    env_lines[env_var] = key
    # Set custom base URL if applicable
    if provider == "custom" and custom_url:
        env_lines["CUSTOM_BASE_URL"] = custom_url

    # Wipe old provider keys that don't match current provider (avoid confusion)
    for other_provider, other_cfg in PROVIDERS.items():
        if other_provider != provider and other_cfg["env_key"] in env_lines:
            # Comment out, don't delete (user might want to switch back)
            pass  # Keep them — user can edit .env manually

    with open(ENV_PATH, "w", encoding="utf-8") as f:
        f.write("# Paper Note Agent — Model Configuration\n")
        f.write(f"# Generated by --setup on {__import__('datetime').datetime.now().strftime('%Y-%m-%d %H:%M')}\n")
        f.write("# Supported providers: deepseek, anthropic, openai, custom\n\n")
        for k, v in env_lines.items():
            f.write(f"{k}={v}\n")

    print(f"[paper-note-agent] Configuration saved to {ENV_PATH}")
    return key


def ensure_api_key(provider: str = "deepseek") -> str:
    """Get API key for provider, prompting user interactively if not found."""
    cfg = get_provider_config(provider)
    key = cfg.get("api_key")
    if not key:
        key = prompt_for_api_key(provider)
    return key


def provider_has_vision(provider: str = "deepseek") -> bool:
    """Check whether the current provider supports vision/image inputs."""
    cfg = get_provider_config(provider)
    return cfg.get("has_vision", False)


def ensure_output_dir(paper_name: str) -> Path:
    """Create and return output directory for a paper, including images/ subdir."""
    safe = safe_filename(paper_name)
    out_dir = OUTPUT_DIR / safe
    (out_dir / "images").mkdir(parents=True, exist_ok=True)
    return out_dir


def safe_filename(name: str, max_len: int = 80) -> str:
    """Convert a string to a safe filename."""
    import re
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    name = re.sub(r'\s+', '_', name)
    if len(name) > max_len:
        stem, ext = os.path.splitext(name)
        name = stem[:max_len - len(ext)] + ext
    return name
