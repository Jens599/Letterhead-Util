#!/usr/bin/env python3
"""
Main entry point for letterhead-util package when run as python -m letterhead_util
"""

from .main import main

if __name__ == "__main__":
    import sys
    sys.exit(main())
