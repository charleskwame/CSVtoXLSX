"""WSGI entry point.

PythonAnywhere's manually configured WSGI file can import ``application`` from
this module after adding the project directory to ``sys.path``.
"""

from __future__ import annotations

import sys
from pathlib import Path

PROJECT_HOME = Path(__file__).resolve().parent
if str(PROJECT_HOME) not in sys.path:
    sys.path.insert(0, str(PROJECT_HOME))

from app import app as application  # noqa: E402

__all__ = ["application"]
