# PowerPoint Content Extractor

Turn a local .pptx presentation into a UTF-8 text report. The report includes slide text, table rows, slide dimensions, and basic image metadata. Hyperlink destinations and speaker notes are opt-in.

## Use

    python -m pip install -r requirements.txt
    python extract_pptx.py sample.pptx report.txt
    python extract_pptx.py sample.pptx full-report.txt --include-links --include-notes

The script runs locally and makes no network requests. By default, the report still includes visible slide text and tables. Review the report before sharing it. Images are described by type, size, and dimensions. The tool does not perform OCR or extract embedded files.

License: MIT.
