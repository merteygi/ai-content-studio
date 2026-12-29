import os
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INPUTS_FOLDER = ROOT / "inputs"
HISTORY_DB = ROOT / "local" / "usage.sqlite3"
LIVE = os.getenv("STUDIO_MODE", "demo") == "live"
DEFAULT_MODEL = os.getenv("STUDIO_MODEL", "").strip() if LIVE else "demo"
if LIVE and (not DEFAULT_MODEL or not os.getenv("OPENAI_API_KEY")):
    raise RuntimeError("Live mode requires STUDIO_MODEL and OPENAI_API_KEY.")
MODEL_INFO = {
    DEFAULT_MODEL: dict(
        name=DEFAULT_MODEL if LIVE else "Offline demo",
        note="Live generation" if LIVE else "Fixed examples · no API calls",
        input_per_million=float(os.getenv("STUDIO_INPUT_RATE", "0")),
        output_per_million=float(os.getenv("STUDIO_OUTPUT_RATE", "0")),
    )
}
