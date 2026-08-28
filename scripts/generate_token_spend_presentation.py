#!/usr/bin/env python3
"""Generate PowerPoint: How to Reduce Token Spend Per Problem Solve."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

# Brand palette
BG_DARK = RGBColor(0x0F, 0x17, 0x2A)
ACCENT = RGBColor(0x06, 0xB6, 0xD4)
ACCENT_SOFT = RGBColor(0x22, 0xD3, 0xEE)
TEXT_WHITE = RGBColor(0xF8, 0xFA, 0xFC)
TEXT_MUTED = RGBColor(0xCB, 0xD5, 0xE1)
HIGHLIGHT = RGBColor(0xFB, 0xBF, 0x24)  # amber for wins
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def set_slide_bg(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_accent_bar(slide, top=Inches(0), height=Inches(0.08)) -> None:
    bar = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Inches(0),
        top,
        SLIDE_W,
        height,
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.fill.background()


def add_footer(slide, text: str) -> None:
    box = slide.shapes.add_textbox(Inches(0.6), Inches(7.05), Inches(12), Inches(0.35))
    tf = box.text_frame
    tf.text = text
    p = tf.paragraphs[0]
    p.font.size = Pt(10)
    p.font.color.rgb = TEXT_MUTED


def add_title_block(slide, title: str, subtitle: str | None = None) -> None:
    title_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.55), Inches(11.8), Inches(1.2))
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = TEXT_WHITE

    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.75), Inches(1.45), Inches(11.8), Inches(0.6))
        stf = sub_box.text_frame
        sp = stf.paragraphs[0]
        sp.text = subtitle
        sp.font.size = Pt(16)
        sp.font.color.rgb = ACCENT_SOFT


def add_bullets(slide, items: list[str], top=Inches(2.0), left=Inches(0.9), width=Inches(11.5), size=18):
    box = slide.shapes.add_textbox(left, top, width, Inches(4.8))
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        p.font.size = Pt(size)
        p.font.color.rgb = TEXT_WHITE
        p.space_after = Pt(10)


def add_callout(slide, text: str, top=Inches(6.0)) -> None:
    shape = slide.shapes.add_shape(1, Inches(0.75), top, Inches(11.8), Inches(0.75))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    shape.line.color.rgb = ACCENT
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SOFT
    p.alignment = PP_ALIGN.CENTER


def title_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide, top=Inches(3.1), height=Inches(0.06))

    main = slide.shapes.add_textbox(Inches(0.9), Inches(1.6), Inches(11.5), Inches(1.5))
    mp = main.text_frame.paragraphs[0]
    mp.text = "Reduce Token Spend"
    mp.font.size = Pt(44)
    mp.font.bold = True
    mp.font.color.rgb = TEXT_WHITE

    sub = slide.shapes.add_textbox(Inches(0.9), Inches(3.35), Inches(11.5), Inches(1.0))
    sp = sub.text_frame.paragraphs[0]
    sp.text = "Practical strategies for AI-assisted problem solving"
    sp.font.size = Pt(22)
    sp.font.color.rgb = ACCENT_SOFT

    tag = slide.shapes.add_textbox(Inches(0.9), Inches(4.5), Inches(11.5), Inches(0.5))
    tp = tag.text_frame.paragraphs[0]
    tp.text = "Cursor · Cloud Agents · Coding Assistants"
    tp.font.size = Pt(14)
    tp.font.color.rgb = TEXT_MUTED


def agenda_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "Agenda", "10 habits + checklist + anti-patterns")
    items = [
        "1. Scope the problem",
        "2. Keep context small",
        "3. Write precise prompts",
        "4. Use the right mode",
        "5. Minimize tool-call churn",
        "6. Constrain output shape",
        "7. Reuse project memory",
        "8. Choose models intentionally",
        "9. Verify cheaply first",
        "10. Session hygiene",
    ]
    add_bullets(slide, items, top=Inches(2.2), size=16)
    add_footer(slide, "Reduce Token Spend")


def tip_slide(prs: Presentation, num: int, title: str, bullets: list[str], win: str) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, f"{num}. {title}")
    add_bullets(slide, bullets, top=Inches(2.0), size=17)
    add_callout(slide, f"Token win: {win}")


def table_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "4. Use the Right Mode", "Match the workflow to the task")

    rows, cols = 5, 2
    table = slide.shapes.add_table(rows, cols, Inches(0.9), Inches(2.2), Inches(11.5), Inches(3.2)).table
    headers = ["Task", "Prefer"]
    data = [
        ("Explain a function", "Ask mode + one @file"),
        ("Debug with evidence", "Agent mode + minimal repro"),
        ("Large refactor", "Plan first, then implement in chunks"),
        ("Review only", "Review the diff, not the whole repo"),
    ]

    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.text = h
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.size = Pt(14)
            p.font.color.rgb = BG_DARK
        cell.fill.solid()
        cell.fill.fore_color.rgb = ACCENT

    for r, row in enumerate(data, start=1):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(13)
                p.font.color.rgb = TEXT_WHITE
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    add_bullets(
        slide,
        [
            "Plan before big edits when architecture is unclear",
            "Ask mode for “what does this do?” — no tool loop needed",
        ],
        top=Inches(5.55),
        size=14,
    )
    add_callout(slide, "Token win: Avoid agent loops for questions that don't need code changes", top=Inches(6.35))
    add_footer(slide, "Reduce Token Spend")


def prompt_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "3. Write Prompts That Reduce Exploration")

    skeleton = slide.shapes.add_textbox(Inches(0.9), Inches(2.0), Inches(5.5), Inches(3.5))
    stf = skeleton.text_frame
    stf.word_wrap = True
    lines = [
        "Goal: [one sentence]",
        "Where: [path or component]",
        "Error: [exact message]",
        "Expected: [correct behavior]",
        "Constraints: [don't change X]",
    ]
    for i, line in enumerate(lines):
        p = stf.paragraphs[0] if i == 0 else stf.add_paragraph()
        p.text = line
        p.font.name = "Courier New"
        p.font.size = Pt(15)
        p.font.color.rgb = ACCENT_SOFT

    examples = slide.shapes.add_textbox(Inches(6.6), Inches(2.0), Inches(5.8), Inches(4.0))
    etf = examples.text_frame
    etf.word_wrap = True
    ex_items = [
        ("Bad", "“Why is this broken?”", TEXT_MUTED),
        ("Good", "“In auth/session.ts, refreshSession() returns null after 24h. Run npm test auth.test.ts -t refresh.”", TEXT_WHITE),
    ]
    for i, (label, text, color) in enumerate(ex_items):
        if i > 0:
            etf.add_paragraph().text = ""
        lp = etf.paragraphs[-1] if i == 0 else etf.add_paragraph()
        lp.text = f"{label}:"
        lp.font.bold = True
        lp.font.size = Pt(14)
        lp.font.color.rgb = ACCENT
        bp = etf.add_paragraph()
        bp.text = text
        bp.font.size = Pt(13)
        bp.font.color.rgb = color

    add_callout(slide, "Token win: Specific prompts cut discovery reads and tool calls")
    add_footer(slide, "Reduce Token Spend")


def checklist_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "Quick Checklist", "Before you send your next prompt")
    items = [
        "☐ One clear goal",
        "☐ Exact path or component named",
        "☐ Error / repro included (trimmed)",
        "☐ Constraints and “do not touch” listed",
        "☐ Only relevant files @ mentioned",
        "☐ Test command specified",
        "☐ Output format requested (minimal diff, bullets, etc.)",
    ]
    add_bullets(slide, items, top=Inches(2.2), size=20)
    add_footer(slide, "Reduce Token Spend")


def anti_patterns_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "Anti-Patterns That Burn Tokens")
    items = [
        "“Look at my whole codebase and improve it”",
        "Pasting 500-line logs with no highlight",
        "Explain + implement + test + docs in one message",
        "Continuing a stale thread after major refactors",
        "Re-asking without new information",
        "@-ing node_modules, dist, or .git",
        "Full rewrites when a 5-line fix would work",
    ]
    add_bullets(slide, items, top=Inches(2.0), size=16)
    add_footer(slide, "Reduce Token Spend")


def formula_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide)
    add_title_block(slide, "Rule of Thumb")

    formula = slide.shapes.add_textbox(Inches(0.9), Inches(2.3), Inches(11.5), Inches(1.2))
    fp = formula.text_frame.paragraphs[0]
    fp.text = "Token spend ≈ (context + turns + tool output) × model cost"
    fp.font.size = Pt(24)
    fp.font.bold = True
    fp.font.color.rgb = ACCENT_SOFT
    fp.alignment = PP_ALIGN.CENTER

    add_bullets(
        slide,
        [
            "1. Smaller context",
            "2. Fewer turns",
            "3. Cheaper model when appropriate",
        ],
        top=Inches(3.8),
        size=22,
    )

    closing = slide.shapes.add_textbox(Inches(0.9), Inches(5.6), Inches(11.5), Inches(0.8))
    cp = closing.text_frame.paragraphs[0]
    cp.text = "The cheapest solve finishes in one well-scoped conversation."
    cp.font.size = Pt(18)
    cp.font.color.rgb = TEXT_WHITE
    cp.alignment = PP_ALIGN.CENTER

    add_footer(slide, "Reduce Token Spend")


def closing_slide(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_accent_bar(slide, top=Inches(3.4), height=Inches(0.06))

    t = slide.shapes.add_textbox(Inches(0.9), Inches(2.2), Inches(11.5), Inches(1.2))
    tp = t.text_frame.paragraphs[0]
    tp.text = "Thank you"
    tp.font.size = Pt(40)
    tp.font.bold = True
    tp.font.color.rgb = TEXT_WHITE
    tp.alignment = PP_ALIGN.CENTER

    s = slide.shapes.add_textbox(Inches(0.9), Inches(3.65), Inches(11.5), Inches(0.8))
    sp = s.text_frame.paragraphs[0]
    sp.text = "Scope tight · Context small · Verify early · Start fresh"
    sp.font.size = Pt(18)
    sp.font.color.rgb = ACCENT_SOFT
    sp.alignment = PP_ALIGN.CENTER


def build_presentation(output_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    title_slide(prs)
    agenda_slide(prs)

    tip_slide(
        prs,
        1,
        "Scope the Problem First",
        [
            "State one concrete outcome — not a vague area",
            "Include constraints: files, tests, acceptance criteria",
            "Share what you already tried",
            "Split work: investigate → fix → test → PR",
        ],
        "One focused turn beats a long re-exploration thread",
    )

    tip_slide(
        prs,
        2,
        "Keep Context Small & Relevant",
        [
            "@ mention only what matters — one file or folder",
            "Prefer narrow selections over entire files",
            "Paste error block + ~20 lines, not full logs",
            "Start a new chat when the topic changes",
        ],
        "Context size often dominates cost more than reply length",
    )

    prompt_slide(prs)
    table_slide(prs)

    tip_slide(
        prs,
        5,
        "Minimize Tool-Call Churn",
        [
            "Give exact paths when you know them",
            "Paste command output you already have",
            "Batch related requests in one message",
            "For CI: paste the failing job snippet only",
        ],
        "Fewer round trips = less accumulated context",
    )

    tip_slide(
        prs,
        6,
        "Constrain Output Shape",
        [
            "Ask for “minimal diff only”",
            "“Root cause in 3 bullets, then fix”",
            "“No refactor beyond what's needed”",
            "Reviews: “blocking issues only”",
        ],
        "Shorter replies cost less on every follow-up",
    )

    tip_slide(
        prs,
        7,
        "Reuse Durable Project Memory",
        [
            "AGENTS.md — stack, tests, style, forbidden patterns",
            ".cursor/rules — repo-specific constraints",
            "Architecture one-pager — auth, DB, API locations",
        ],
        "One rules file replaces paragraphs every session",
    )

    tip_slide(
        prs,
        8,
        "Choose Models Intentionally",
        [
            "Fast models: boilerplate, formatting, simple refactors",
            "Strong models: subtle bugs, security, cross-service issues",
            "Escalate only when stuck — not for trivial edits",
        ],
        "Match model strength to problem difficulty",
    )

    tip_slide(
        prs,
        9,
        "Verify Cheaply Before Iterating",
        [
            "1. Reproduce locally (one command)",
            "2. Run targeted test (-t TestName)",
            "3. Lint / typecheck touched files",
            "4. Full CI only when locally green",
        ],
        "One correct fix beats five speculative patches",
    )

    tip_slide(
        prs,
        10,
        "Session Hygiene",
        [
            "New chat per task once resolved",
            "Don't carry unrelated diffs or old errors",
            "Summarize when continuing: “Fixed A; remaining: B”",
            "Cloud agents: one branch / PR per concern",
        ],
        "Fresh context beats a 50-message thread",
    )

    checklist_slide(prs)
    anti_patterns_slide(prs)
    formula_slide(prs)
    closing_slide(prs)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    print(f"Saved: {output_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    out = Path(__file__).resolve().parents[1] / "docs" / "Reduce-Token-Spend.pptx"
    build_presentation(out)
