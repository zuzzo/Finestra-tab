from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtWidgets import QApplication

if __package__ is None:
    # Consente l'esecuzione diretta (python app/main.py) risolvendo i moduli locali.
    sys.path.append(str(Path(__file__).resolve().parent.parent))

from app.ui.tabs_window import TransparentTabsWindow


def main() -> None:
    """Entry point dell'applicazione."""
    app = QApplication(sys.argv)
    window = TransparentTabsWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
