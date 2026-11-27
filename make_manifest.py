"""Builds manifest.xml from manifest.template.xml.

Usage:  python make_manifest.py https://example.github.io/outlook-autocc 1.0.0.0

The first argument is the HTTPS address where the docs/ folder is published
(no trailing slash). The second is the add-in version: raise it after every
change to the site, so Outlook stops using its cached copy.
"""
import sys
import xml.dom.minidom
from pathlib import Path
from urllib.parse import urlsplit

HERE = Path(__file__).resolve().parent


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    base = sys.argv[1].rstrip("/")
    version = sys.argv[2]
    parts = urlsplit(base)
    if parts.scheme != "https" or not parts.netloc:
        sys.exit("The address must start with https://")
    if len(version.split(".")) != 4 or not all(p.isdigit() for p in version.split(".")):
        sys.exit("The version must look like 1.0.0.0")
    origin = f"{parts.scheme}://{parts.netloc}"

    text = (HERE / "manifest.template.xml").read_text(encoding="utf-8")
    text = text.replace("{{BASE}}", base).replace("{{ORIGIN}}", origin).replace("{{VERSION}}", version)
    if "{{" in text:
        sys.exit("A placeholder was left in the template.")
    xml.dom.minidom.parseString(text.encode("utf-8"))  # fails loudly if the XML is broken

    out = HERE / "manifest.xml"
    out.write_text(text, encoding="utf-8")
    print(f"Wrote {out}")


if __name__ == "__main__":
    main()
