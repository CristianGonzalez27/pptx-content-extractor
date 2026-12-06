"""Extract a local PowerPoint presentation to a UTF-8 text report."""

import argparse
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu


def shape_lines(shapes, include_links, depth=0):
    indent = "  " * depth
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from shape_lines(shape.shapes, include_links, depth + 1)
            continue

        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                if paragraph.text.strip():
                    yield f"{indent}[TEXT] {paragraph.text.strip()}"
                if include_links:
                    for run in paragraph.runs:
                        address = run.hyperlink.address
                        if address:
                            yield f"{indent}[LINK] {run.text} -> {address}"

        if shape.has_table:
            for row in shape.table.rows:
                cells = " | ".join(cell.text.replace("\n", " / ") for cell in row.cells)
                yield f"{indent}[TABLE] {cells}"

        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            image = shape.image
            yield (
                f"{indent}[IMAGE] {image.content_type}, {len(image.blob)} bytes, "
                f"{Emu(shape.width).inches:.2f} x {Emu(shape.height).inches:.2f} in"
            )


def extract(source, *, include_links=False, include_notes=False):
    presentation = Presentation(source)
    lines = [
        f"Slides: {len(presentation.slides)}",
        f"Canvas: {Emu(presentation.slide_width).inches:.2f} x "
        f"{Emu(presentation.slide_height).inches:.2f} in",
    ]
    for number, slide in enumerate(presentation.slides, 1):
        lines.append(f"\n=== Slide {number} ===")
        lines.extend(shape_lines(slide.shapes, include_links))
        if include_notes and slide.has_notes_slide:
            frame = slide.notes_slide.notes_text_frame
            if frame is not None and frame.text.strip():
                lines.append(f"[NOTES] {frame.text.strip()}")
    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Input .pptx file")
    parser.add_argument("output", type=Path, help="New .txt report")
    parser.add_argument("--include-links", action="store_true", help="Include hyperlink destinations")
    parser.add_argument("--include-notes", action="store_true", help="Include speaker notes")
    args = parser.parse_args()
    if args.source.suffix.lower() != ".pptx" or args.output.suffix.lower() != ".txt":
        parser.error("Provide a .pptx source and a .txt output.")
    if args.output.exists():
        parser.error("Choose an output file that does not already exist.")
    report = extract(
        args.source, include_links=args.include_links, include_notes=args.include_notes
    )
    with args.output.open("x", encoding="utf-8") as output:
        output.write(report)


if __name__ == "__main__":
    main()
