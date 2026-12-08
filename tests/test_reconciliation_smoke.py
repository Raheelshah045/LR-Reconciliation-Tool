"""Compatibility entry point used by the existing Windows EXE workflow."""
import sys
from smoke_exe import main

if len(sys.argv) > 1:
    sys.argv = [sys.argv[0], "--exe", sys.argv[1]]
else:
    sys.argv = [sys.argv[0]]

main()
