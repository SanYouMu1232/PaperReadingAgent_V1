"""Backward-compatible entry point with reading-note word-count control enabled."""
from __future__ import annotations


def main() -> None:
    from src.llm.wordcount_control import apply_wordcount_env, enable_wordcount_control

    apply_wordcount_env()
    enable_wordcount_control()

    from src.main import main as real_main
    real_main()


if __name__ == "__main__":
    main()
