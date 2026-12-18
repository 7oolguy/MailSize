"""PyInstaller entry point (a package's __main__ can't be the script directly)."""
import sys

from mailsize.__main__ import main

sys.exit(main())
