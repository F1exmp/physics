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


def _title(slide, text, size=None):
    if size is None:
        if len(text) <= 55:
            size = 40
        elif len(text) <= 80:
            size = 34
        else:
            size = 30
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), W - Inches(1), Inches(1.0))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = DARK
    return box


def _fit_size(items, width, available_height, base_size, min_size=18):
    """Подбирает максимальный читаемый размер, который помещается на слайд."""
    usable_width_pt = width * 72 - 24
    available_pt = available_height * 72
    size = base_size
    while size > min_size:
        char_width = size * 0.52
        chars_per_line = max(10, int(usable_width_pt / char_width))
        lines = 0
        for it in items:
            text = it[1] if isinstance(it, tuple) else it
            lines += max(1, -(-(len(text) + 2) // chars_per_line))
        total = lines * (size * 1.25 + 8)
        if total <= available_pt:
            break
        size -= 2
    return size


def _body(slide, items, left=0.7, top=1.4, width=11.9, size=26, bottom=None):
    if bottom is None:
        bottom = 7.1
    available_height = max(1.0, bottom - top)
    size = _fit_size(items, width, available_height, size, min_size=18)
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(available_height)
    )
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
            box = sl.shapes.add_textbox(Inches(0.8), Inches(1.6), W - Inches(1.6), Inches(4.3))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            title_len = len(s[1])
            p.font.size = Pt(52 if title_len <= 55 else 44 if title_len <= 80 else 38)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            if len(s) > 2 and s[2]:
                p2 = tf.add_paragraph()
                p2.text = s[2]
                p2.font.size = Pt(30 if len(s[2]) <= 70 else 26)
                p2.font.color.rgb = RGBColor(0xCF, 0xDD, 0xEE)
            if len(s) > 3 and s[3]:
                p3 = tf.add_paragraph()
                p3.text = s[3]
                p3.font.size = Pt(24)
                p3.font.color.rgb = RGBColor(0xAF, 0xC5, 0xE0)
        elif kind == "section":
            sl = _add(prs)
            _bg(sl, ACCENT)
            box = sl.shapes.add_textbox(Inches(0.8), Inches(2.4), W - Inches(1.6), Inches(2.6))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            p.font.size = Pt(48 if len(s[1]) <= 45 else 40)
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
            _body(sl, list(s[2]), top=1.5, width=5.6, size=24)
            _body(sl, list(s[3]), left=6.9, top=1.5, width=5.6, size=24)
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
                size = 52
            elif text_len <= 70:
                size = 44
            elif text_len <= 95:
                size = 38
            else:
                size = 32
            p.font.size = Pt(size)
            p.font.bold = True
            p.font.color.rgb = DARK
            p.alignment = 1
            if len(s) > 3 and s[3]:
                _body(sl, s[3] if isinstance(s[3], list) else [s[3]], top=3.4, size=24)
        elif kind == "task":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            _body(sl, [s[2]], top=1.5, size=30)
        elif kind == "solution":
            sl = _add(prs)
            _bg(sl)
            _title(sl, s[1])
            has_answer = len(s) > 3 and s[3]
            _body(sl, list(s[2]), top=1.4, size=26, bottom=6.0 if has_answer else None)
            if has_answer:
                abox = sl.shapes.add_textbox(Inches(0.7), Inches(6.1), W - Inches(1.4), Inches(1.1))
                tf = abox.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = s[3]
                p.font.size = Pt(30 if len(s[3]) <= 70 else 26)
                p.font.bold = True
                p.font.color.rgb = ACCENT
        elif kind == "end":
            sl = _add(prs)
            _bg(sl, DARK)
            box = sl.shapes.add_textbox(Inches(0.8), Inches(1.6), W - Inches(1.6), H - Inches(2.2))
            tf = box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s[1]
            p.font.size = Pt(44 if len(s[1]) <= 30 else 38)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            items = list(s[2]) if len(s) > 2 else []
            items_size = _fit_size(items, 11.7, 4.2, 28, min_size=18)
            for it in items:
                p2 = tf.add_paragraph()
                p2.text = "• " + it
                p2.font.size = Pt(items_size)
                p2.font.color.rgb = RGBColor(0xCF, 0xDD, 0xEE)
        else:
            raise ValueError("unknown slide kind: " + kind)
    prs.save(path)
    return path


SLIDE_RE = re.compile(r"^#{1,2}\s+Слайд\s+(\d+)(?:\s*[.:]\s*(.*?))?\s*$", re.M)
KEY_RE = re.compile(r"^\*\*([^*]+?):\*\*\s*(.*)$")
ANSWER_RE = re.compile(r"^\*\*Ответ:\s*(.*?)\*\*\s*$")
BULLET_RE = re.compile(r"^(\s*)[-*•]\s+(.*)$")
HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
PLAN_MARKER_RE = re.compile(r"^\*\*Текст на слайде:\*\*\s*(.*)$")
KNOWN_FIELDS = {
    "Заголовок",
    "Подзаголовок",
    "Внизу",
    "Заголовок-разделитель",
    "Крупно",
    "Левая колонка",
    "Правая колонка",
    "Условие",
    "Ответ",
    "Пояснение",
}


def _clean_md(s):
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"__(.+?)__", r"\1", s)
    s = s.strip()
    if len(s) > 1 and s.startswith("`") and s.endswith("`"):
        s = s[1:-1].strip()
    return s


def _entry_items(entries):
    return [e[1] for e in entries]


def _parse_slide_block(heading, lines, is_first=False):
    heading = (heading or "").strip()
    plan = False
    for idx, raw in enumerate(lines):
        pm = PLAN_MARKER_RE.match(raw.strip())
        if pm:
            plan = True
            rest = pm.group(1).strip()
            lines = ([rest] if rest else []) + lines[idx + 1:]
            break

    fields = {}
    extra_fields = {}
    entries = []
    left = []
    right = []
    mode = "main"

    def put(entry):
        if mode == "left":
            left.append(entry)
        elif mode == "right":
            right.append(entry)
        else:
            entries.append(entry)

    for raw in lines:
        line = raw.rstrip()
        s = line.strip()
        if not s or s == "---" or re.fullmatch(r"[-*_]{3,}", s):
            continue

        hm = HEADING_RE.match(s)
        if hm:
            text = _clean_md(hm.group(2).strip())
            if text:
                put(("heading", text))
            continue

        bm = BULLET_RE.match(line)
        if bm:
            indent = len(bm.group(1).expandtabs(4))
            level = 1 if indent >= 2 else 0
            text = _clean_md(bm.group(2).strip())
            if text:
                item = (level, text) if level else text
                put(("bullet", item))
            continue

        if not plan:
            am = ANSWER_RE.match(s)
            if am:
                fields["Ответ"] = "Ответ: " + _clean_md(am.group(1).strip())
                continue

            km = KEY_RE.match(s)
            if km:
                key = km.group(1).strip()
                value = _clean_md(km.group(2).strip())
                if key in KNOWN_FIELDS:
                    if key == "Ответ":
                        value = "Ответ: " + value
                    fields[key] = value
                    if key == "Левая колонка":
                        mode = "left"
                    elif key == "Правая колонка":
                        mode = "right"
                    continue
                extra_fields[key] = value
                put(("plain", _clean_md(s)))
                continue
        else:
            km = KEY_RE.match(s)
            if km:
                extra_fields[km.group(1).strip()] = _clean_md(km.group(2).strip())

        put(("plain", _clean_md(s)))

    heading_l = heading.lower()

    # Старый формат без заголовка слайда: первая строка — заголовок, и т.п.
    if not heading and not plan and not fields:
        plain_entries = [e for e in entries if e[0] in ("plain", "heading")]
        if is_first:
            plain_lines = [e[1] for e in plain_entries]
            return (
                "title",
                plain_lines[0] if plain_lines else "",
                plain_lines[1] if len(plain_lines) > 1 else "",
                plain_lines[2] if len(plain_lines) > 2 else "",
            )
        if (
            len(plain_entries) == 1
            and not any(e[0] == "bullet" for e in entries)
            and mode == "main"
        ):
            return ("section", plain_entries[0][1])

        title = ""
        body = entries
        if (
            entries
            and entries[0][0] in ("plain", "heading")
            and not left
            and not right
        ):
            title = entries[0][1]
            body = entries[1:]

        answer = None
        for idx in range(len(body) - 1, -1, -1):
            if body[idx][0] == "plain" and body[idx][1].lower().startswith("ответ"):
                answer = body[idx][1]
                body = body[:idx] + body[idx + 1:]
                break

        body_items = _entry_items(body)
        title_l = title.strip().lower()
        if answer is not None:
            return ("solution", title or "Решение", body_items, answer)
        if (
            re.match(
                r"^(задача|проверь себя|контрольный вопрос|вопрос)\b", title_l
            )
            and "решение" not in title_l
            and len(body_items) == 1
        ):
            return ("task", title, body_items[0])
        if title_l.startswith(("домашнее задание", "спасибо за внимание", "конец")):
            return ("end", title, body_items)
        return ("bullets", title, body_items)

    is_title = (
        heading_l.startswith("титульн")
        or ("Подзаголовок" in fields and "Заголовок" in fields)
        or (is_first and "Заголовок" in fields and not entries and not left and not right)
    )
    if is_title:
        heading_texts = [e[1] for e in entries if e[0] == "heading"]
        plain_texts = [e[1] for e in entries if e[0] == "plain"]
        title = fields.get("Заголовок") or extra_fields.get("Заголовок")
        if not title:
            title = heading_texts[0] if heading_texts else (
                plain_texts[0] if plain_texts else heading
            )
        subtitle = fields.get("Подзаголовок") or extra_fields.get("Тема") or ""
        if not subtitle and len(heading_texts) >= 2:
            subtitle = heading_texts[1]
        if not subtitle and len(plain_texts) >= 2:
            subtitle = plain_texts[1]
        bottom = fields.get("Внизу", "")
        if not bottom:
            cls = extra_fields.get("Класс", "").strip()
            if cls:
                num = re.sub(r"\D", "", cls)
                bottom = f"Физика, {num} класс" if num else f"Физика, {cls}"
            elif len(heading_texts) >= 3:
                bottom = heading_texts[2]
        return ("title", title, subtitle, bottom)

    if plan:
        body = list(entries)
        if (
            body
            and body[0][0] in ("plain", "heading")
            and body[0][1].rstrip(":").strip().lower()
            == heading.rstrip(":").strip().lower()
        ):
            body = body[1:]
        is_end = heading_l.startswith(("конец", "финальн", "заверш")) or (
            "спасибо за внимание" in heading_l
        )
        if is_end:
            heads = [e for e in body if e[0] == "heading"]
            if heads:
                end_title = heads[0][1]
                skip_first = True
                items = []
                for e in body:
                    if skip_first and e is heads[0]:
                        skip_first = False
                        continue
                    items.append(e[1])
            else:
                end_title = heading
                items = _entry_items(body)
            return ("end", end_title, items)
        return ("bullets", heading, _entry_items(body))

    if "Заголовок-разделитель" in fields:
        return ("section", fields["Заголовок-разделитель"])

    items = _entry_items(entries)
    is_end = (
        heading_l.startswith(("заверш", "конец", "финальн"))
        or "спасибо за внимание" in heading_l
    )
    if is_end:
        return ("end", fields.get("Заголовок") or heading, items)

    if "Крупно" in fields:
        return (
            "formula",
            heading or fields.get("Заголовок", ""),
            fields["Крупно"],
            items or fields.get("Пояснение", ""),
        )

    if "Левая колонка" in fields or "Правая колонка" in fields:
        return (
            "two_col",
            heading or fields.get("Заголовок", ""),
            _entry_items(left),
            _entry_items(right),
        )

    if "Условие" in fields:
        condition = fields["Условие"]
        if items:
            condition = "\n".join([condition] + items)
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
        slides.append(
            _parse_slide_block(match.group(2), block.splitlines(), is_first=(i == 0))
        )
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
