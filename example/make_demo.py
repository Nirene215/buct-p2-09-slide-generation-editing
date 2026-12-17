"""Make a synthetic editing exercise, never an official case or its answer.

Requires python-pptx 1.0.2 (PyPI). The built-in template supplies the master
and Title Only layout. All other content is synthetic. No network calls.
"""

import argparse
import json
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt


STUDY = (
    "We measured nitrate concentration in two water samples.",
    "One reading per sample limits the comparison to this pair.",
    "These readings are synthetic and are for demonstration only.",
)
CASE = {
    "case_id": "synthetic-nitrate-edit",
    "audience": "Lab group",
    "language": "English",
    "duration_seconds": 60,
    "slide_count": 2,
    "starting_deck": "starter.pptx",
    "sources": ["study.txt", "readings.csv"],
    "output_contract": [
        "case_id", "status", "sources", "uncertainty", "changes", "slides", "pptx", "pdf"
    ],
}
TASK = """# Synthetic editing example only

Correct the transcription error for sample B on slide 2 of starter.pptx.
Use readings.csv for the measurements and study.txt for the study design.
Edit only the slide 2 title, the corresponding cell of its editable table
and the slide 2 speaker notes. Keep the original precision, units and caveat.
Preserve slide 1, the master, layouts, slide order and all other content.
The talk is in English for a lab group, two slides in 60 seconds.
Return the revised editable deck, a rendered PDF, a page-level source map,
the change record and a result.json matching the output contract.
"""
INK, TEAL, MINT, PAPER = "102F40", "066F6A", "77E0C0", "F8FAF8"


def style(frame, text, size, color, bold=False, align=PP_ALIGN.LEFT):
    frame.text = text
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    paragraph.space_before = paragraph.space_after = Pt(0)
    font = paragraph.runs[0].font
    font.name, font.size, font.bold = "Arial", Pt(size), bold
    font.color.rgb = RGBColor.from_string(color)


def label(slide, name, top, height, text, size, color, bold=False):
    pos = (Inches(0.82), Inches(top), Inches(11.70), Inches(height))
    if name == "Claim":
        shape = slide.shapes.title
        shape.left, shape.top, shape.width, shape.height = pos
    else:
        shape = slide.shapes.add_textbox(*pos)
    shape.name = name
    frame = shape.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = Pt(0)
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    style(frame, text, size, color, bold)


def page(deck, background):
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(background)
    return slide


def starter(path):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(40 / 3), Inches(7.5)
    deck.core_properties.title = "Nitrate readings | Synthetic editing exercise"
    deck.core_properties.author = "Synthetic example"

    first = page(deck, INK)
    label(first, "Section", .58, .40, "WATER CHEMISTRY    /    SYNTHETIC EXAMPLE", 15, MINT, True)
    label(first, "Claim", 1.96, .98, "Two samples were measured once each", 41, PAPER, True)
    label(first, "Design", 3.32, .61, STUDY[0], 24, PAPER)
    label(first, "Limit", 4.08, .61, STUDY[1], 22, MINT)
    label(first, "Source", 6.58, .45, "Study design    /    study.txt", 14, "C2D6DD")
    first.notes_slide.notes_text_frame.text = " ".join((STUDY[2], STUDY[0], STUDY[1]))

    second = page(deck, PAPER)
    label(second, "Claim", 1.08, .93, "Sample B measured 6.10 mg/L of nitrate", 40, INK, True)
    obj = second.shapes.add_table(3, 2, Inches(.82), Inches(2.42), Inches(11.70), Inches(2.76))
    obj.name = "Readings"
    for row, values in enumerate((("Sample", "Nitrate (mg/L)"), ("A", "4.20"), ("B", "6.10"))):
        for column, value in enumerate(values):
            cell = obj.table.cell(row, column)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string((INK, "E6EFEE", "D6EEE8")[row])
            cell.margin_left = cell.margin_right = Inches(.30)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            style(cell.text_frame, value, 20 if not row else 25, INK if row else PAPER,
                  row != 1, PP_ALIGN.RIGHT if column else PP_ALIGN.LEFT)
    label(second, "Section", .48, .40, "MEASUREMENTS    /    SYNTHETIC EXAMPLE", 15, TEAL, True)
    label(second, "Limit", 5.52, .56, STUDY[1], 21, TEAL)
    label(second, "Source", 6.58, .45, "Source    /    readings.csv and study.txt", 14, "435E6B")
    second.notes_slide.notes_text_frame.text = (
        "Sample B measured 6.10 mg/L of nitrate. These readings describe only this pair of samples."
    )
    deck.save(str(path))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="New or empty directory for synthetic inputs")
    parser.add_argument("--v2",action="store_true",help="Add a machine-readable workorder and the public seven-field interface")
    args=parser.parse_args()
    directory=args.directory
    directory.mkdir(parents=True, exist_ok=True)
    if any(directory.iterdir()):
        parser.error("Please specify a new or empty directory.")
    starter(directory / "starter.pptx")
    case=CASE.copy()
    if args.v2:
        case["output_contract"]=["case_id","status","editable_source","export_artifact","content_map","compliance_checks","exceptions"]
        objects=[dict(slide=2,id=2),dict(slide=2,id=3,cell=[3,2]),dict(slide=2,notes=True)]
        wo=dict(mode="edit",fixed_order=["Design","Measurements"],locked_slides=[1],
                allowed_objects=objects,preserve_objects=[dict(slide=2,id=5)],
                edits=[dict(obj,find="6.10",text="6.01",reason="Correct B against readings.csv L3") for obj in objects])
        (directory/"artifacts").mkdir()
        (directory/"artifacts/slide-workorder.json").write_text(json.dumps(wo,indent=2),"utf-8")
        data=dict(slides=[dict(role="Design",claim=STUDY[0],scope=STUDY[1]),
                          dict(role="Measurements",claim="Sample B measured 6.01 mg/L of nitrate",
                               comparison="Sample A measured 4.20 mg/L of nitrate")])
        (directory/"material.json").write_text(json.dumps(data,indent=2),"utf-8")
    for name, content in {
        "study.txt": "\n".join(STUDY) + "\n",
        "readings.csv": "sample,nitrate_mg_L\nA,4.20\nB,6.01\n",
        "case.json": json.dumps(case, indent=2) + "\n",
        "task.md": TASK,
    }.items():
        (directory / name).write_text(content, encoding="utf-8")
    print(f"Synthetic example inputs only: {directory}")


if __name__ == "__main__":
    main()
