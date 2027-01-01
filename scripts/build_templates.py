#!/usr/bin/env python3
"""Generates the premium templates into public/templates/v1 (see README.md)."""
import deck
import decks
import documents
import more_sheets
import resume
import sheets
from common import LANGS, OUT

if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    for lang in LANGS:
        for kind in (resume, documents, sheets, more_sheets, deck, decks):
            kind.build(lang)
    for file in sorted(OUT.glob("*.*")):
        print(f"{file.stat().st_size / 1024:7.0f} KB  {file.name}")
