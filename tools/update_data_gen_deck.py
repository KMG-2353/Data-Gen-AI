from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


SOURCE = Path('/Users/sagarpanwar/Downloads/Data-Gen-AI.pptx')
OUTPUT = Path('/Users/sagarpanwar/repos/Projects/KMG/Data-Gen-AI/Data-Gen-AI-Updated.pptx')


def copy_shape(shape, slide):
    newel = deepcopy(shape.element)
    slide.shapes._spTree.insert_element_before(newel, 'p:extLst')


def copy_header(source_slide, target_slide, title):
    # The first three shapes are the common rule line, corner mark and section header.
    for shape in list(source_slide.shapes)[:3]:
        copy_shape(shape, target_slide)
    header_group = target_slide.shapes[2]
    for child in header_group.shapes:
        if hasattr(child, 'text_frame') and child.text_frame:
            child.text = f'\n{title}\n'


def add_text(slide, x, y, w, h, text='', size=22, bold=False,
             color='000000', font='Aptos', align=PP_ALIGN.LEFT,
             margin=0.05, valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    return box


def add_rich_block(slide, x, y, w, h, heading, body, heading_size=22, body_size=17):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    p = tf.paragraphs[0]
    p.space_after = Pt(5)
    r = p.add_run()
    r.text = heading
    r.font.name = 'Aptos'
    r.font.size = Pt(heading_size)
    r.font.bold = True
    r.font.color.rgb = RGBColor.from_string('1F1F1F')
    for line in body.split('\n'):
        p = tf.add_paragraph()
        p.text = line
        p.level = 0
        p.space_after = Pt(5)
        p.font.name = 'Aptos'
        p.font.size = Pt(body_size)
        p.font.color.rgb = RGBColor.from_string('404040')
    return box


def add_footer(slide, number):
    add_text(slide, 18.0, 10.0, 1.0, 0.25, str(number), size=10, color='707070', align=PP_ALIGN.RIGHT)


def main():
    prs = Presentation(str(SOURCE))
    source_slide = prs.slides[5]  # Existing "Current Features" slide supplies the shared layout.

    # 9. Overview and positioning
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'Agent Overview')
    add_text(slide, 1.0, 2.0, 18.0, 1.0,
             'A practical AI assistant that turns existing insurance Excel templates into realistic, consistent test data.',
             size=27, bold=True)
    add_text(slide, 1.0, 3.02, 18.0, 0.72,
             'It combines fast generation with rule-based validation so QA teams spend less time preparing data and more time testing.',
             size=22, color='404040')
    add_rich_block(slide, 1.0, 4.55, 8.1, 1.65, 'Works with the template you already use',
                   'Reads workbook sheets and headers, then preserves the expected output structure for download.', 20, 16)
    add_rich_block(slide, 10.4, 4.55, 8.1, 1.65, 'Built for realistic QA scenarios',
                   'Supports natural-language instructions, selected states and lines of business, and linked multi-sheet data.', 20, 16)
    add_text(slide, 1.0, 7.35, 18.0, 0.9,
             'Outcome: faster test-data setup with fewer broken relationships and fewer manual corrections.',
             size=23, bold=True, color='1F1F1F')
    add_footer(slide, 9)

    # 10. Template intelligence and coverage
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'Template-Aware Generation')
    add_text(slide, 1.0, 1.95, 18.0, 0.55,
             'The agent detects the workbook structure and applies the right generation behavior for the template.',
             size=22, color='404040')
    add_rich_block(slide, 1.0, 2.85, 8.1, 5.9, 'Understands the workbook',
                   '• Detects the policy/template type from headers\n'
                   '• Reads every populated sheet and extracts row-1 headers\n'
                   '• Handles duplicate headers without losing the original layout\n'
                   '• Keeps sheet names and output structure available for download\n'
                   '• Applies template-specific rules only where they belong', 21, 17)
    add_rich_block(slide, 10.4, 2.85, 8.1, 5.9, 'Current insurance coverage',
                   'RRG · IMS · Inland Marine · Dwelling Fire · Homeowners\n'
                   'Cargo · Auto Physical Damage · Wind/Hail · Commercial Package\n'
                   'Personal Auto Policy · Generic Excel templates\n\n'
                   'The same upload-and-generate experience remains available across these workflows.', 21, 17)
    add_footer(slide, 10)

    # 11. Scenario and cross-sheet behavior
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'Scenario-Driven Test Data')
    add_text(slide, 1.0, 1.95, 18.0, 0.55,
             'Users can describe the shape of the test case in plain language; the agent carries it through related sheets.',
             size=22, color='404040')
    add_text(slide, 1.0, 2.95, 18.0, 0.7,
             '“1 insured: 20 vehicles, 8 class codes”', size=27, bold=True, color='1F1F1F')
    add_rich_block(slide, 1.0, 4.15, 5.35, 3.7, '1. Interpret',
                   'Parses insured counts, vehicle/location counts, and class-of-business counts from the instruction.', 20, 17)
    add_rich_block(slide, 7.3, 4.15, 5.35, 3.7, '2. Generate',
                   'Uses the scenario to shape parent and child rows, instead of relying only on a generic row count.', 20, 17)
    add_rich_block(slide, 13.6, 4.15, 5.0, 3.7, '3. Reconcile',
                   'Maintains Test IDs and cross-sheet joins, expands child schedules, and caps counts at supported limits.', 20, 17)
    add_text(slide, 1.0, 8.35, 18.0, 0.65,
             'No scenario? Existing template-specific defaults continue to apply.', size=20, color='404040')
    add_footer(slide, 11)

    # 12. Quality layer
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'Quality & Consistency Controls')
    add_text(slide, 1.0, 1.95, 18.0, 0.55,
             'Generation is followed by deterministic checks that reduce the common failure modes of LLM-created data.',
             size=22, color='404040')
    add_rich_block(slide, 1.0, 2.85, 8.1, 5.8, 'Hard checks after generation',
                   '• Valid phone, ZIP, date, state, and policy-field formats\n'
                   '• Allowed dropdown values and template-specific enums\n'
                   '• Effective/expiration date relationships\n'
                   '• Row counts and child-schedule limits\n'
                   '• Test ID roster and cross-sheet consistency\n'
                   '• Output sanitization before Excel download', 21, 17)
    add_rich_block(slide, 10.4, 2.85, 8.1, 5.8, 'More realistic variation',
                   '• Varies addresses, dropdowns, and child-row counts across insureds\n'
                   '• Keeps related city/state/ZIP values together\n'
                   '• Supports selected states and IMS lines of business\n'
                   '• Personal Auto can pre-check addresses with public verification services\n'
                   '• Uses a layered rulebook so prompts and validators stay aligned', 21, 17)
    add_footer(slide, 12)

    # 13. Client value and operating flow
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'What the Client Gets')
    add_text(slide, 1.0, 1.95, 18.0, 0.55,
             'A repeatable path from an existing workbook to usable test data.', size=22, color='404040')
    add_rich_block(slide, 1.0, 2.95, 5.35, 4.5, 'Input',
                   'Upload an .xlsx template\n\nChoose the number of records\n\nOptionally select states, LOBs, drivers, vehicles, or add a plain-language instruction.', 21, 18)
    add_rich_block(slide, 7.3, 2.95, 5.35, 4.5, 'Processing',
                   'The agent detects the template, generates sheet-aware data, applies policy rules, and reconciles related rows.', 21, 18)
    add_rich_block(slide, 13.6, 2.95, 5.0, 4.5, 'Output',
                   'Download a multi-sheet Excel workbook ready for QA execution, with the expected sheets, headers, formats, and relationships.', 21, 18)
    add_text(slide, 1.0, 8.25, 18.0, 0.8,
             'Best fit: teams that repeatedly prepare insurance test data from structured Excel templates.',
             size=23, bold=True, color='1F1F1F')
    add_footer(slide, 13)

    # 14. Agentic Hub link
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    copy_header(source_slide, slide, 'Agentic Hub')
    add_text(slide, 1.0, 2.25, 18.0, 0.7,
             'Explore the agent and its wider capabilities:', size=26, bold=True)
    link_box = add_text(slide, 1.0, 3.35, 18.0, 0.8,
                        'https://agents-hub-six.vercel.app/', size=30,
                        bold=True, color='0563C1')
    link_box.text_frame.paragraphs[0].runs[0].hyperlink.address = 'https://agents-hub-six.vercel.app/'
    add_text(slide, 1.0, 4.55, 16.5, 1.4,
             'Open the Agentic Hub to view the live experience and learn more about the Data Gen Agent.',
             size=22, color='404040')
    add_footer(slide, 14)

    prs.save(str(OUTPUT))
    print(f'Saved {OUTPUT} with {len(prs.slides)} slides')


if __name__ == '__main__':
    main()
