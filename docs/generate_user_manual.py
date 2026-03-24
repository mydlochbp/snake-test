#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate User Manual for Nokia Snake Game"""

import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# PONT Design System Colors
PONT_TEAL = RGBColor(28, 168, 158)
PONT_TEAL_DARK = RGBColor(27, 79, 114)
PONT_TEAL_HEX = "1CA89E"
PONT_TEXT_PRIMARY = RGBColor(26, 29, 33)

SKILL_DIR = os.path.expanduser('~/.claude/skills/generate-project-docs/templates')
HEADER_IMAGE_PATH = os.path.join(SKILL_DIR, 'pont_header.png')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__))


def setup_styles(doc):
    """Configure document styles with PONT Design System"""
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.font.color.rgb = PONT_TEXT_PRIMARY

    for level in ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4']:
        h = doc.styles[level]
        h.font.name = 'Calibri'
        h.font.color.rgb = PONT_TEAL_DARK
        h.font.bold = True

    doc.styles['Heading 1'].font.size = Pt(20)
    doc.styles['Heading 2'].font.size = Pt(16)
    doc.styles['Heading 3'].font.size = Pt(13)
    doc.styles['Heading 4'].font.size = Pt(11)


def add_pont_page_header(doc):
    """Add PONT header image to document header (appears on ALL pages)."""
    if os.path.exists(HEADER_IMAGE_PATH):
        section = doc.sections[0]
        section.top_margin = Cm(3.0)
        section.header_distance = Cm(0.8)
        header = section.header
        header.is_linked_to_previous = False
        hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_after = Pt(0)
        hp.paragraph_format.space_before = Pt(0)
        hp.clear()
        run = hp.add_run()
        run.add_picture(HEADER_IMAGE_PATH, width=Inches(6.5))


def add_title_page(doc):
    """Add title page content."""
    title_para = doc.add_paragraph()
    title_run = title_para.add_run("Nokia Snake Game\nUser Manual")
    title_run.bold = True
    title_run.font.size = Pt(24)
    title_run.font.color.rgb = PONT_TEAL_DARK
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    info_table = doc.add_table(rows=2, cols=2)
    info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    data = [
        ("Version:", "1.0"),
        ("Project:", "Nokia Snake Game"),
    ]
    for i, (label, value) in enumerate(data):
        cell_label = info_table.rows[i].cells[0]
        cell_value = info_table.rows[i].cells[1]
        cell_label.text = ""
        cell_value.text = ""
        run_l = cell_label.paragraphs[0].add_run(label)
        run_l.bold = True
        run_l.font.size = Pt(11)
        run_l.font.name = 'Calibri'
        run_v = cell_value.paragraphs[0].add_run(value)
        run_v.font.size = Pt(11)
        run_v.font.name = 'Calibri'

    doc.add_paragraph()

    sep_para = doc.add_paragraph()
    sep_run = sep_para.add_run("\u2500" * 60)
    sep_run.font.color.rgb = PONT_TEAL
    sep_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_page_break()


def create_styled_table(doc, headers, data):
    """Create a table with PONT teal header background."""
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'

    for i, header_text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        para = cell.paragraphs[0]
        run = para.add_run(header_text)
        run.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)
        run.font.size = Pt(11)
        run.font.name = 'Calibri'
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), PONT_TEAL_HEX)
        cell._tc.get_or_add_tcPr().append(shading)

    for row_data in data:
        row_cells = table.add_row().cells
        for i, value in enumerate(row_data):
            row_cells[i].text = str(value) if value else ""
            for run in row_cells[i].paragraphs[0].runs:
                run.font.size = Pt(11)
                run.font.name = 'Calibri'

    return table


def add_bullet(doc, text, level=0):
    """Add a bullet point paragraph."""
    p = doc.add_paragraph(text, style='List Bullet')
    p.paragraph_format.left_indent = Cm(1.27 + level * 0.63)
    return p


def create_document():
    doc = Document()
    setup_styles(doc)
    add_pont_page_header(doc)
    add_title_page(doc)

    # --- 1. Introduction ---
    doc.add_heading("1. Introduction", 1)

    doc.add_heading("1.1 Purpose", 2)
    doc.add_paragraph(
        "This User Manual provides instructions for playing the Nokia Snake Game, "
        "a browser-based recreation of the classic Snake game popularized by Nokia mobile phones. "
        "The game is designed to run entirely in a web browser with no installation required."
    )

    doc.add_heading("1.2 Target Audience", 2)
    doc.add_paragraph(
        "This manual is intended for all users who wish to play the Nokia Snake Game. "
        "No technical knowledge is required."
    )

    doc.add_heading("1.3 System Requirements", 2)
    create_styled_table(doc,
        ["Requirement", "Details"],
        [
            ["Web Browser", "Any modern browser (Chrome, Firefox, Edge, Safari)"],
            ["JavaScript", "Must be enabled in the browser"],
            ["Input Device", "Keyboard (desktop) or touchscreen (mobile)"],
            ["Screen Resolution", "Minimum 400 x 600 pixels recommended"],
        ]
    )

    doc.add_paragraph()
    doc.add_page_break()

    # --- 2. Getting Started ---
    doc.add_heading("2. Getting Started", 1)

    doc.add_heading("2.1 Launching the Game", 2)
    doc.add_paragraph("To start the Nokia Snake Game:")
    doc.add_paragraph("1.\tOpen the file snake.html in your web browser.", style='List Number')
    doc.add_paragraph("2.\tThe game loads instantly \u2014 no internet connection is needed.", style='List Number')
    doc.add_paragraph("3.\tYou will see a virtual Nokia phone with the start screen displayed.", style='List Number')

    doc.add_paragraph()
    doc.add_paragraph("[Screenshot: Start screen showing the Nokia phone interface with \u201c~ SNAKE ~\u201d title \u2014 to be added]")

    doc.add_heading("2.2 Start Screen", 2)
    doc.add_paragraph(
        "When the game loads, the start screen displays the game title, "
        "your highest score (Hi), and instructions to begin. "
        "The high score is saved in your browser and persists between sessions."
    )

    doc.add_paragraph()
    doc.add_page_break()

    # --- 3. How to Play ---
    doc.add_heading("3. How to Play", 1)

    doc.add_heading("3.1 Starting a Game", 2)
    doc.add_paragraph("You can start a new game in two ways:")
    add_bullet(doc, "Click the Play button on the phone interface")
    add_bullet(doc, "Press the Enter key on your keyboard")

    doc.add_heading("3.2 Game Objective", 2)
    doc.add_paragraph(
        "Guide the snake to eat the food that appears on the screen. "
        "Each piece of food consumed earns 10 points and causes the snake to grow longer. "
        "The game ends when the snake collides with a wall or its own body."
    )

    doc.add_heading("3.3 Controls", 2)
    doc.add_paragraph("The game supports three input methods:")

    doc.add_heading("3.3.1 Keyboard Controls", 3)
    create_styled_table(doc,
        ["Key", "Action"],
        [
            ["\u2191 Arrow Up / W", "Move snake up"],
            ["\u2193 Arrow Down / S", "Move snake down"],
            ["\u2190 Arrow Left / A", "Move snake left"],
            ["\u2192 Arrow Right / D", "Move snake right"],
            ["Enter", "Start a new game"],
            ["P / Space", "Pause / Resume the game"],
        ]
    )

    doc.add_paragraph()

    doc.add_heading("3.3.2 On-Screen Buttons", 3)
    doc.add_paragraph(
        "The virtual Nokia phone displays directional buttons (\u25b2 \u25bc \u25c0 \u25b6) "
        "below the screen. Click these buttons to change the snake\u2019s direction. "
        "Two action buttons are also available:"
    )
    create_styled_table(doc,
        ["Button", "Action"],
        [
            ["Play", "Start a new game"],
            ["| |", "Pause / Resume the game"],
        ]
    )

    doc.add_paragraph()

    doc.add_heading("3.3.3 Touch / Swipe Controls (Mobile)", 3)
    doc.add_paragraph(
        "On touchscreen devices, swipe on the game canvas in the desired direction "
        "to change the snake\u2019s movement. Swipe gestures are detected as up, down, left, or right."
    )

    doc.add_paragraph()
    doc.add_page_break()

    # --- 4. Game Mechanics ---
    doc.add_heading("4. Game Mechanics", 1)

    doc.add_heading("4.1 Scoring", 2)
    create_styled_table(doc,
        ["Event", "Points"],
        [
            ["Food consumed", "+10 points"],
            ["Wall collision", "Game Over"],
            ["Self collision", "Game Over"],
        ]
    )

    doc.add_paragraph()

    doc.add_heading("4.2 Speed Progression", 2)
    doc.add_paragraph(
        "The game starts at a moderate speed. Each time the snake eats food, "
        "the speed increases slightly, making the game progressively more challenging. "
        "The speed has a minimum cap to keep the game playable."
    )

    doc.add_heading("4.3 High Score", 2)
    doc.add_paragraph(
        "Your highest score is automatically saved in the browser\u2019s local storage. "
        "It is displayed on the start screen and during gameplay. "
        "The high score persists across sessions but is specific to the browser and device."
    )

    doc.add_heading("4.4 Food Appearance", 2)
    doc.add_paragraph(
        "Food appears as a blinking square on the game grid. "
        "It spawns at a random position that does not overlap with the snake\u2019s body. "
        "A new food item appears immediately after the previous one is consumed."
    )

    doc.add_heading("4.5 Pause and Resume", 2)
    doc.add_paragraph(
        "Press P, Space, or click the | | button to pause the game. "
        "A \u201cPAUSED\u201d overlay appears on the screen. "
        "Press the same key or button again to resume."
    )

    doc.add_paragraph()
    doc.add_page_break()

    # --- 5. Game Over ---
    doc.add_heading("5. Game Over", 1)

    doc.add_paragraph("The game ends when one of the following occurs:")
    add_bullet(doc, "The snake hits any of the four walls")
    add_bullet(doc, "The snake collides with its own body")

    doc.add_paragraph(
        "After a game over, the screen displays your final score and high score. "
        "To play again, click the Play button or press Enter."
    )

    doc.add_paragraph()
    doc.add_paragraph("[Screenshot: Game Over screen showing final score \u2014 to be added]")

    doc.add_paragraph()
    doc.add_page_break()

    # --- 6. Tips and Strategies ---
    doc.add_heading("6. Tips and Strategies", 1)

    add_bullet(doc, "Plan your path ahead \u2014 the snake cannot reverse direction, so anticipate turns early.")
    add_bullet(doc, "Stay near the centre of the grid to give yourself more room to manoeuvre.")
    add_bullet(doc, "Avoid trapping yourself along the edges, especially as the snake grows longer.")
    add_bullet(doc, "The game speeds up as your score increases \u2014 keep your reactions sharp.")
    add_bullet(doc, "Use the pause feature (P or Space) if you need a moment to plan your next move.")

    doc.add_paragraph()
    doc.add_page_break()

    # --- 7. Troubleshooting ---
    doc.add_heading("7. Troubleshooting", 1)

    create_styled_table(doc,
        ["Issue", "Possible Cause", "Solution"],
        [
            [
                "Game does not load",
                "JavaScript is disabled",
                "Enable JavaScript in your browser settings"
            ],
            [
                "Black or blank screen",
                "Browser does not support HTML5 Canvas",
                "Update your browser to the latest version"
            ],
            [
                "High score not saved",
                "Local storage is disabled or in private/incognito mode",
                "Use a standard browser window with local storage enabled"
            ],
            [
                "On-screen buttons not responding",
                "Touch events blocked",
                "Ensure no browser extensions are blocking touch/click events"
            ],
            [
                "Game feels too fast",
                "Normal speed progression",
                "Start a new game \u2014 speed resets at the beginning of each round"
            ],
        ]
    )

    doc.add_paragraph()
    doc.add_page_break()

    # --- 8. Technical Information ---
    doc.add_heading("8. Technical Information", 1)

    doc.add_heading("8.1 Technology Stack", 2)
    create_styled_table(doc,
        ["Component", "Technology"],
        [
            ["Markup", "HTML5"],
            ["Styling", "CSS3 (inline)"],
            ["Game Logic", "Vanilla JavaScript"],
            ["Rendering", "HTML5 Canvas API"],
            ["Data Storage", "Browser Local Storage (high score)"],
        ]
    )

    doc.add_paragraph()

    doc.add_heading("8.2 File Structure", 2)
    create_styled_table(doc,
        ["File", "Description"],
        [
            ["snake.html", "Single self-contained HTML file with all game code, styles, and logic"],
        ]
    )

    doc.add_paragraph()

    doc.add_heading("8.3 Game Grid", 2)
    doc.add_paragraph(
        "The game runs on a 20 \u00d7 20 grid (300 \u00d7 300 pixel canvas with 15-pixel cells). "
        "The snake and food occupy individual grid cells."
    )

    # --- Save ---
    filepath = os.path.join(OUTPUT_DIR, "09_User_Manual.docx")
    doc.save(filepath)
    return filepath


if __name__ == "__main__":
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    result = create_document()
    print(f"User Manual generated: {result}")
