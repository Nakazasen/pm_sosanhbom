"""Direct Development Runner for Kyocera SSBOM Manager.

Runs the latest source code in src/ immediately without requiring packaging.
"""

from __future__ import annotations

import sys
from pathlib import Path

# Add project root to sys.path so 'src' and modules can be imported cleanly
root_dir = Path(__file__).resolve().parent
if str(root_dir) not in sys.path:
    sys.path.insert(0, str(root_dir))

from src.gui.app import main

if __name__ == "__main__":
    main()
