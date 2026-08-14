"""Make the skill's analysis module importable from the test suite."""

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "skill" / "media-vision" / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))
