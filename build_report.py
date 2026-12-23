#!/usr/bin/env python3
"""Convenience entry point: python build_report.py --input ... --groups ... --out ..."""
from social_weekly_report.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
