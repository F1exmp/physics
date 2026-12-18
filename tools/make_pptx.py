# -*- coding: utf-8 -*-
"""Генератор презентаций PowerPoint для уроков физики.

Использование из командной строки (основной способ — из шаблона presentation.md):
    python tools/make_pptx.py lessons/8/8_45_Тема/8_45_Тема_presentation.md

Использование из Python:
    from tools.make_pptx import make_pptx_from_md, make_pptx
    make_pptx_from_md("lessons/8/8_45_Тема/8_45_Тема_presentation.md")

    slides = [
        ("title", "Заголовок презентации", "Подзаголовок", "Нижняя строка"),
        ("section", "Название раздела"),
        ("bullets", "Заголовок слайда", ["Пункт 1", "Пункт 2", ...]),
        ("two_col", "Заголовок", ["левые пункты"], ["правые пункты"]),
        ("formula", "Заголовок", "Формула", "Пояснение"),
        ("task", "Задача № 1", "Условие задачи..."),          # слайд 1: условие
        ("solution", "Задача № 1 — решение", ["шаг 1", "шаг 2"], "Ответ: ..."),
        ("end", "Домашнее задание", ["п. 1, вопросы", ...]),
    ]
    make_pptx("path/to/file.pptx", slides)

Формат Markdown-файла презентации описан в
templates/class_number_theme/presentation.md.
"""
import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

DARK = RGBColor(0x1F, 0x3B, 0x63)
ACCENT = RGBColor(0x2E, 0x74, 0xB5)
GRAY = RGBColor(0x44, 0x44, 0x44)
LIGHT = RGBColor(0xF2, 0xF5, 0xFA)

W, H = Inches(13.333), Inches(7.5)

TEMPLATE_PATH = os.path.normpath(
    os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "..",
        "templates",
        "class_number_theme",
        "presentation_template.pptx",
    )
)


def _bg(slide, color=LIGHT):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def _title(slide, text, size=32):
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), W - Inches(1), Inches(0.9))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = DARK
    return box


def _body(slide, items, left=0.7, top=1.4, width=11.9, size=20):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), H - Inches(top + 0.4))
    tf = box.text_frame
    tf.word_wrap = True
    first = True
    for it in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        level = 0
        text = it
        if isinstance(it, tuple):
            level, text = it
        p.text = ("• " if level >= 0 else "") + text if level >= 0 else text
        p.level = max(level, 0)
        p.font.size = Pt(size - 2 * max(level, 0))
        p.font.color.rgb = GRAY
        p.space_after = Pt(8)
    return box


def _clear_slides(prs):
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def _new_presentation():
    if os.path.exists(TEMPLATE_PATH):
        prs = Presentation(TEMPLATE_PATH)
        _clear_slides(prs)
    else:
        prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    return prs


def _blank_layout(prs):
    for layout in prs.slide_layouts:
        if len(layout.placeholders) == 0:
            return layout
    return prs.slide_layouts[6]


def _add(prs, layout_blank=True):
    return prs.slides.add_slide(_blank_layout(prs))


def make_pptx(path, slides, footer="7 класс"):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    prs = _new_presentation()
    for s in slides:
        kind = s[0]
        if kind == "title":
            sl = _add(prs)
            _bg(sl, DARK)
            box = sl.shapes.add_textbox(Inches(0.8), Inches(2.2), W - Inches(1.6), Inches(2.6))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            p.font.size = Pt(40)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            if len(s) > 2 and s[2]:
                p2 = tf.add_paragraph()
                p2.text = s[2]
                p2.font.size = Pt(22)
                p2.font.color.rgb = RGBColor(0xCF, 0xDD, 0xEE)
            if len(s) > 3 and s[3]:
                p3 = tf.add_paragraph()
                p3.text = s[3]
                p3.font.size = Pt(18)
                p3.font.color.rgb = RGBColor(0xAF, 0xC5, 0xE0)
        elif kind == "section":
            sl = _add(prs)
            _bg(sl, ACCENT)
            box = sl.shapes.add_textbox(Inches(0.8), Inches(2.8), W - Inches(1.6), Inches(2))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            p.font.size = Pt(36)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        elif kind == "bullets":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            _body(sl, list(s[2]))
        elif kind == "two_col":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            _body(sl, list(s[2]), top=1.5, width=5.6, size=18)
            _body(sl, list(s[3]), left=6.9, top=1.5, width=5.6, size=18)
        elif kind == "formula":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            fbox = sl.shapes.add_textbox(Inches(0.7), Inches(1.7), W - Inches(1.4), Inches(1.4))
            tf = fbox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[2]
            text_len = len(s[2])
            if text_len <= 45:
                size = 40
            elif text_len <= 70:
                size = 32
            elif text_len <= 95:
                size = 28
            else:
                size = 24
            p.font.size = Pt(size)
            p.font.bold = True
            p.font.color.rgb = DARK
            p.alignment = 1
            if len(s) > 3 and s[3]:
                _body(sl, s[3] if isinstance(s[3], list) else [s[3]], top=3.3, size=18)
        elif kind == "task":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            _body(sl, [s[2]], top=1.5, size=22)
        elif kind == "solution":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            _body(sl, list(s[2]), top=1.4, size=18)
            if len(s) > 3 and s[3]:
                abox = sl.shapes.add_textbox(Inches(0.7), Inches(6.2), W - Inches(1.4), Inches(1))
                tf = abox.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = s[3]
                p.font.size = Pt(24 if len(s[3]) <= 70 else 20)
                p.font.bold = True
                p.font.color.rgb = ACCENT
        elif kind == "end":
            sl = _add(prs)
            _bg(sl, DARK)
            box = sl.shapes.add_textbox(Inches(0.8), Inches(2.4), W - Inches(1.6), Inches(2.5))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            p.font.size = Pt(36)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            if len(s) > 2:
                for it in s[2]:
                    p2 = tf.add_paragraph()
                    p2.text = "• " + it
                    p2.font.size = Pt(20)
                    p2.font.color.rgb = RGBColor(0xCF, 0xDD, 0xEE)
        else:
            raise ValueError("unknown slide kind: " + kind)
    prs.save(path)
    return path


SLIDE_RE = re.compile(r"^##\s+Слайд\s+(\d+)(?:\s*[.:]\s*(.*?))?\s*$", re.M)
KEY_RE = re.compile(r"^\*\*([^*]+?):\*\*\s*(.*)$")
ANSWER_RE = re.compile(r"^\*\*Ответ:\s*(.*?)\*\*\s*$")
BULLET_RE = re.compile(r"^(\s*)[-*•]\s+(.*)$")


def _parse_slide_block(heading, lines):
    fields = {}
    items = []
    left = []
    right = []
    mode = "main"

    def put(item):
        if mode == "left":
            left.append(item)
        elif mode == "right":
            right.append(item)
        else:
            items.append(item)

    for raw in lines:
        line = raw.rstrip()
        s = line.strip()
        if not s or s == "---" or s.startswith("#"):
            continue

        bm = BULLET_RE.match(line)
        if bm:
            indent = len(bm.group(1).expandtabs(4))
            level = 1 if indent >= 2 else 0
            put((level, bm.group(2).strip()) if level else bm.group(2).strip())
            continue

        am = ANSWER_RE.match(s)
        if am:
            fields["Ответ"] = "Ответ: " + am.group(1).strip()
            continue

        km = KEY_RE.match(s)
        if km:
            key, value = km.group(1).strip(), km.group(2).strip()
            if key == "Ответ":
                value = "Ответ: " + value
            fields[key] = value
            if key == "Левая колонка":
                mode = "left"
            elif key == "Правая колонка":
                mode = "right"
            continue

        put(s)

    heading = (heading or "").strip()

    if heading.lower().startswith("титульн") or (
        "Подзаголовок" in fields and "Заголовок" in fields and not items
    ):
        return (
            "title",
            fields.get("Заголовок", heading),
            fields.get("Подзаголовок", ""),
            fields.get("Внизу", ""),
        )

    if "Заголовок-разделитель" in fields:
        return ("section", fields["Заголовок-разделитель"])

    if heading.lower().startswith("заверш") or (
        "Заголовок" in fields and "Подзаголовок" not in fields and items
    ):
        return ("end", fields.get("Заголовок") or heading, items)

    if "Крупно" in fields:
        return (
            "formula",
            heading or fields.get("Заголовок", ""),
            fields["Крупно"],
            items or fields.get("Пояснение", ""),
        )

    if "Левая колонка" in fields or "Правая колонка" in fields:
        return ("two_col", heading or fields.get("Заголовок", ""), left, right)

    if "Условие" in fields:
        condition = fields["Условие"]
        extra = [it[1] if isinstance(it, tuple) else it for it in items]
        if extra:
            condition = "\n".join([condition] + extra)
        return ("task", heading or "Задача", condition)

    if "Ответ" in fields:
        return ("solution", heading or "Решение", items, fields["Ответ"])

    return ("bullets", heading or fields.get("Заголовок", ""), items)


def parse_presentation_md(text):
    """Разбирает presentation.md по шаблону в список слайдов для make_pptx."""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    matches = list(SLIDE_RE.finditer(text))
    if not matches:
        raise ValueError(
            "В файле нет слайдов. Используйте шаблон "
            "templates/class_number_theme/presentation.md "
            "(заголовки вида '## Слайд 1. ...')."
        )

    slides = []
    for i, match in enumerate(matches):
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        block = text[match.end():end]
        slides.append(_parse_slide_block(match.group(2), block.splitlines()))
    return slides


def make_pptx_from_md(md_path, pptx_path=None):
    """Создаёт презентацию из файла *_presentation.md по шаблону."""
    with open(md_path, encoding="utf-8-sig") as f:
        slides = parse_presentation_md(f.read())
    if pptx_path is None:
        base, _ = os.path.splitext(md_path)
        if base.endswith("_presentation"):
            base = base[: -len("_presentation")]
        pptx_path = base + ".pptx"
    return make_pptx(pptx_path, slides)


def main(argv=None):
    import argparse

    parser = argparse.ArgumentParser(
        description="Генератор презентаций PowerPoint из шаблона presentation.md"
    )
    parser.add_argument("input", help="путь к файлу *_presentation.md")
    parser.add_argument("-o", "--output", help="путь к итоговому .pptx (необязательно)")
    args = parser.parse_args(argv)
    path = make_pptx_from_md(args.input, args.output)
    print("Saved:", path)


if __name__ == "__main__":
    main()
