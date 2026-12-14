"""Snapshot renderer: ``deck.json`` -> one raster image per slide.

This is the zero-engine path behind ``pptx_studio_export(format: 'pdf'|'png')``.
It exists because PDF/PNG must be obtainable on macOS and Linux without
PowerPoint, LibreOffice or a browser: everything it needs is the deck model
plus Pillow.

Geometry uses the same conversion the canvas uses (1 in = 96 px) so the two
never drift apart:

    scale      = width / (slide_w * 96)
    pixels     = inches * 96 * scale
    text size  = pt * 96 / 72 * scale

Fidelity is honest: this is a *snapshot*, not the authoritative artefact. The
.pptx is. Receipts say ``engine: snapshot`` and the docs say "fonts depend on
this host".

CLI
---
    python snapshot.py <deck.json> --out <dir> [--width 1920]
        [--range all|1,3] [--format png|jpeg] [--quality 88]

Prints one JSON line (``{"ok": true, ...}``) so ``lib/python.js`` can parse it.
"""
import argparse
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fonts as fontkit  # noqa: E402

DEFAULT_SIZE = {"w": 13.333, "h": 7.5}
DEFAULT_THEME = {
    "colors": {
        "ink": "#0F172A",
        "muted": "#94A3B8",
        "accent": "#22D3EE",
        "surface": "#F1F5F9",
        "background": "#FFFFFF",
    },
    "fonts": {"latin": "", "ea": "", "heading": ""},
}
CHART_PALETTE = ["#2563EB", "#22D3EE", "#F59E0B", "#10B981", "#EF4444", "#8B5CF6", "#EC4899", "#64748B"]


# ── colour helpers ───────────────────────────────────────────────────────────


def parse_color(value, default=None):
    """Parse ``#RGB`` / ``#RRGGBB`` / ``#RRGGBBAA`` into ``(r, g, b, a)``."""
    if not isinstance(value, str):
        return default
    text = value.strip().lstrip("#")
    try:
        if len(text) == 3:
            text = "".join(ch * 2 for ch in text)
        if len(text) == 6:
            text += "FF"
        if len(text) != 8:
            return default
        return (
            int(text[0:2], 16),
            int(text[2:4], 16),
            int(text[4:6], 16),
            int(text[6:8], 16),
        )
    except ValueError:
        return default


def over(fg, bg):
    """Composite ``fg`` (with alpha) over opaque ``bg``."""
    a = fg[3] / 255.0
    return (
        int(round(fg[0] * a + bg[0] * (1 - a))),
        int(round(fg[1] * a + bg[1] * (1 - a))),
        int(round(fg[2] * a + bg[2] * (1 - a))),
        255,
    )


def mix(color, other, ratio):
    """Blend two colours by ``ratio`` (0 -> color, 1 -> other)."""
    return tuple(int(round(color[i] * (1 - ratio) + other[i] * ratio)) for i in range(3)) + (255,)


# ── text layout ──────────────────────────────────────────────────────────────


class TextEngine:
    """Font cache + line breaking shared by every text-bearing element."""

    def __init__(self, scale, resolution):
        self.scale = scale
        self.resolution = resolution
        self._cache = {}
        self.warnings = []
        self._warned_missing_font = False

    def font(self, size_pt, bold=False, italic=False):
        size_px = max(4, int(round(size_pt * 96.0 / 72.0 * self.scale)))
        key = (size_px, bool(bold))
        cached = self._cache.get(key)
        if cached is not None:
            return cached
        from PIL import ImageFont

        path = self.resolution["bold"]["path"] if bold else None
        index = self.resolution["bold"]["index"] if bold else self.resolution["regular"]["index"]
        if not path:
            path = self.resolution["regular"]["path"]
        font = None
        if path:
            try:
                font = ImageFont.truetype(path, size_px, index=int(index or 0))
            except Exception:  # noqa: BLE001 - a broken font file must not kill the render
                font = None
        if font is None:
            try:
                font = ImageFont.load_default(size=size_px)
            except TypeError:  # Pillow < 10 has no size kwarg
                font = ImageFont.load_default()
            if not self._warned_missing_font:
                self._warned_missing_font = True
                self.warnings.append("没有找到中文字体，文字可能显示为方块（可用 PPTX_STUDIO_FONT 指定字体文件）")
        # Pillow has no synthetic bold: thicken with a hairline stroke instead.
        if bold and not self.resolution["bold"]["path"]:
            setattr(font, "_ps_stroke", max(1, size_px // 22))
        self._cache[key] = font
        return font

    def segments(self, paragraph, base_style):
        """Flatten one paragraph into ``[(text, font, colour, underline)]``."""
        style = dict(base_style)
        for key in ("size", "bold", "italic", "underline", "color", "align"):
            if paragraph.get(key) is not None:
                style[key] = paragraph[key]
        size = float(style.get("size") or 18)
        bold = bool(style.get("bold"))
        color = parse_color(style.get("color"), (15, 23, 42, 255))
        underline = bool(style.get("underline"))
        runs = paragraph.get("runs")
        if isinstance(runs, list) and runs:
            out = []
            for run in runs:
                if not isinstance(run, dict):
                    continue
                text = run.get("text")
                if not isinstance(text, str) or text == "":
                    continue
                r_size = float(run.get("size") or size)
                r_bold = bool(run.get("bold", bold))
                r_color = parse_color(run.get("color"), color)
                out.append((text, self.font(r_size, r_bold), r_color, bool(run.get("underline", underline)), r_size))
            if out:
                return out, style
        text = paragraph.get("text")
        if not isinstance(text, str):
            text = ""
        return [(text, self.font(size, bold), color, underline, size)], style

    def layout(self, paragraphs, max_width, base_style=None):
        """Greedy per-character wrap; CJK has no spaces to break on."""
        lines = []
        for paragraph in paragraphs:
            segments, style = self.segments(paragraph, base_style or {})
            current = []
            width = 0.0
            for text, font, color, underline, size in segments:
                for ch in text:
                    if ch == "\n":
                        lines.append((current, style, size))
                        current, width = [], 0.0
                        continue
                    adv = font.getlength(ch)
                    if current and width + adv > max_width:
                        lines.append((current, style, size))
                        current, width = [], 0.0
                        if ch == " ":
                            continue
                    current.append((ch, font, color, underline))
                    width += adv
            lines.append((current, style, size))
        return lines

    def draw(self, draw, box, paragraphs, style):
        """Draw wrapped text inside ``box`` (pixels) honouring align/anchor."""
        left, top, right, bottom = box
        if right <= left or bottom <= top:
            return
        lines = self.layout(paragraphs, max(8.0, right - left), style)
        spacing = float(style.get("lineSpacing") or 1.18)
        # spaceAfter is a pt value in the model; convert to px on this scale.
        space_after = float(style.get("spaceAfter") or 0) * 96.0 / 72.0 * self.scale
        align = style.get("align") or "left"
        anchor = style.get("anchor") or "top"
        rendered = []
        total = 0.0
        for glyphs, line_style, size in lines:
            # Line height follows the biggest glyph on the line.
            biggest = size
            for _ch, font, _colour, _underline in glyphs:
                try:
                    biggest = max(biggest, font.size * 72.0 / 96.0 / self.scale)
                except AttributeError:
                    pass
            line_h = biggest * 96.0 / 72.0 * self.scale * spacing
            rendered.append((glyphs, line_h))
            total += line_h
        total += space_after * max(0, len(rendered) - 1)
        if anchor == "middle":
            y = top + (bottom - top - total) / 2.0
        elif anchor == "bottom":
            y = bottom - total
        else:
            y = top
        for glyphs, line_h in rendered:
            line_w = sum(font.getlength(ch) for ch, font, _colour, _underline in glyphs)
            if align == "center":
                x = left + (right - left - line_w) / 2.0
            elif align == "right":
                x = right - line_w
            else:
                x = left
            cursor = x
            for ch, font, color, underline in glyphs:
                stroke = getattr(font, "_ps_stroke", 0)
                try:
                    draw.text((cursor, y), ch, font=font, fill=color, stroke_width=stroke, stroke_fill=color)
                except TypeError:
                    draw.text((cursor, y), ch, font=font, fill=color)
                advance = font.getlength(ch)
                if underline and ch.strip() != "":
                    underline_y = y + line_h * 0.94
                    draw.line([(cursor, underline_y), (cursor + advance, underline_y)], fill=color, width=1)
                cursor += advance
            y += line_h + space_after


# ── element renderers ────────────────────────────────────────────────────────


class SlideRenderer:
    def __init__(self, deck, width, deck_dir):
        self.deck = deck
        size = deck.get("size") or DEFAULT_SIZE
        self.slide_w = float(size.get("w") or DEFAULT_SIZE["w"])
        self.slide_h = float(size.get("h") or DEFAULT_SIZE["h"])
        self.width = int(width)
        self.scale = self.width / (self.slide_w * 96.0)
        self.height = max(1, int(round(self.slide_h * 96.0 * self.scale)))
        self.deck_dir = deck_dir
        self.theme = deck.get("theme") or DEFAULT_THEME
        self.resolution = fontkit.resolve()
        self.text = TextEngine(self.scale, self.resolution)
        self.warnings = []

    # -- units ------------------------------------------------------------
    def px(self, inches):
        return inches * 96.0 * self.scale

    def box_px(self, box):
        x, y, w, h = [float(v) for v in box]
        return (self.px(x), self.px(y), self.px(x + w), self.px(y + h))

    # -- slide ------------------------------------------------------------
    def render_slide(self, slide):
        from PIL import Image, ImageDraw

        bg = parse_color((slide.get("background") or {}).get("color"), (255, 255, 255, 255))
        image = Image.new("RGBA", (self.width, self.height), bg)
        draw = ImageDraw.Draw(image, "RGBA")
        for element in slide.get("elements") or []:
            if not isinstance(element, dict):
                continue
            try:
                self.render_element(image, draw, element, bg)
            except Exception as exc:  # noqa: BLE001 - one broken element must not blank the page
                self.warnings.append("元素 %s 渲染失败：%s" % (element.get("id"), exc))
        return image.convert("RGB")

    def render_element(self, image, draw, element, bg):
        kind = element.get("type")
        box = element.get("box")
        if not isinstance(box, list) or len(box) != 4:
            return
        left, top, right, bottom = self.box_px(box)
        shadow = element.get("shadow")
        if kind not in ("text", "line") and shadow:
            self.draw_shadow(draw, left, top, right, bottom, element.get("radius") or 0)
        if kind == "rect":
            self.draw_rect(draw, left, top, right, bottom, element, bg)
        elif kind == "text":
            self.draw_text(draw, (left, top, right, bottom), element)
        elif kind == "image":
            self.draw_image(image, left, top, right, bottom, element)
        elif kind == "line":
            color = parse_color(element.get("line") or element.get("fill"), (100, 116, 139, 255))
            width = max(1, int(round(self.px(float(element.get("lineWidth") or 1) / 72.0))))
            draw.line([(left, top), (right, bottom)], fill=color, width=width)
        elif kind == "table":
            self.draw_table(draw, (left, top, right, bottom), element)
        elif kind == "chart":
            self.draw_chart(draw, (left, top, right, bottom), element)
        else:
            # group and anything unknown: a dashed placeholder, same as the canvas.
            draw.rectangle([left, top, right, bottom], outline=(148, 163, 184, 255), width=1)

    def draw_shadow(self, draw, left, top, right, bottom, radius):
        offset_x = self.px(0.02)
        offset_y = self.px(0.03)
        draw.rounded_rectangle(
            [left + offset_x, top + offset_y, right + offset_x, bottom + offset_y],
            radius=self.px(float(radius)) if radius else 0,
            fill=(15, 23, 42, 46),
        )

    def draw_rect(self, draw, left, top, right, bottom, element, bg):
        fill = parse_color(element.get("fill"))
        line = parse_color(element.get("line"))
        radius = self.px(float(element.get("radius") or 0))
        line_width = max(1, int(round(self.px(float(element.get("lineWidth") or 1) / 72.0))))
        if fill is not None:
            fill = over(fill, bg)
        if line is not None:
            line = over(line, bg)
        if radius > 0:
            draw.rounded_rectangle([left, top, right, bottom], radius=radius, fill=fill, outline=line, width=line_width)
        else:
            draw.rectangle([left, top, right, bottom], fill=fill, outline=line, width=line_width)

    def draw_text(self, draw, box, element):
        style = element.get("style") or {}
        paragraphs = element.get("paragraphs")
        if not isinstance(paragraphs, list) or not paragraphs:
            paragraphs = [{"text": element.get("text") or ""}]
        merged = [p for p in paragraphs if isinstance(p, dict)]
        self.text.draw(draw, box, merged, style)

    def draw_image(self, image, left, top, right, bottom, element):
        from PIL import Image

        src = element.get("src")
        if not isinstance(src, str) or src == "":
            return
        path = src if os.path.isabs(src) else os.path.join(self.deck_dir, src)
        if not os.path.exists(path):
            self.warnings.append("图片缺失：%s" % src)
            return
        with Image.open(path) as raw:
            picture = raw.convert("RGBA")
        target = (max(1, int(round(right - left))), max(1, int(round(bottom - top))))
        # PowerPoint stretches a picture into its frame; do the same.
        picture = picture.resize(target, Image.LANCZOS)
        image.alpha_composite(picture, (int(round(left)), int(round(top))))

    def draw_table(self, draw, box, element):
        table = element.get("table") or {}
        rows = [row for row in (table.get("rows") or []) if isinstance(row, list)]
        if not rows:
            return
        left, top, right, bottom = box
        cols = max(len(row) for row in rows)
        if cols == 0:
            return
        header = table.get("header") is True
        col_w = (right - left) / cols
        row_h = (bottom - top) / len(rows)
        ink = parse_color((self.theme.get("colors") or {}).get("ink"), (15, 23, 42, 255))
        surface = parse_color((self.theme.get("colors") or {}).get("surface"), (241, 245, 249, 255))
        border = (203, 213, 225, 255)
        size_pt = 12.0
        for row_index, row in enumerate(rows):
            y0 = top + row_index * row_h
            for col_index in range(cols):
                x0 = left + col_index * col_w
                cell = row[col_index] if col_index < len(row) else ""
                fill = surface if (header and row_index == 0) else None
                if fill is not None:
                    draw.rectangle([x0, y0, x0 + col_w, y0 + row_h], fill=fill)
                draw.rectangle([x0, y0, x0 + col_w, y0 + row_h], outline=border, width=1)
                text = "" if cell is None else str(cell)
                if text.strip() == "":
                    continue
                pad = self.px(0.08)
                style = {
                    "size": size_pt,
                    "bold": header and row_index == 0,
                    "color": "#%02X%02X%02X" % ink[:3],
                    "anchor": "middle",
                    "align": "left",
                }
                self.text.draw(draw, (x0 + pad, y0 + 1, x0 + col_w - pad, y0 + row_h - 1), [{"text": text}], style)

    def draw_chart(self, draw, box, element):
        chart = element.get("chart") or {}
        kind = chart.get("kind") or "column"
        categories = [str(c) for c in (chart.get("categories") or [])]
        series = [s for s in (chart.get("series") or []) if isinstance(s, dict)]
        values = [[float(v) for v in (s.get("values") or []) if isinstance(v, (int, float))] for s in series]
        if not series or not categories:
            draw.rectangle(box, outline=(203, 213, 225, 255), width=1)
            return
        left, top, right, bottom = box
        ink = parse_color((self.theme.get("colors") or {}).get("ink"), (15, 23, 42, 255))
        muted = parse_color((self.theme.get("colors") or {}).get("muted"), (148, 163, 184, 255))
        grid = (226, 232, 240, 255)
        colors = []
        for index, one in enumerate(series):
            colors.append(parse_color(one.get("color"), None) or parse_color(CHART_PALETTE[index % len(CHART_PALETTE)]))
        if kind in ("pie", "doughnut"):
            self.draw_pie(draw, box, categories, values[0], colors[0] if len(colors) == 1 else CHART_PALETTE, kind)
            return
        # plot area with margins for axis labels
        plot_left = left + (right - left) * 0.10
        plot_right = right - (right - left) * 0.03
        plot_top = top + (bottom - top) * 0.06
        plot_bottom = bottom - (bottom - top) * 0.16
        flat = [v for group in values for v in group]
        peak = max(flat) if flat else 1.0
        peak = peak if peak > 0 else 1.0
        # grid + value axis
        for step in range(0, 5):
            y = plot_bottom - (plot_bottom - plot_top) * step / 4.0
            draw.line([(plot_left, y), (plot_right, y)], fill=grid, width=1)
        draw.line([(plot_left, plot_top), (plot_left, plot_bottom)], fill=muted, width=1)
        draw.line([(plot_left, plot_bottom), (plot_right, plot_bottom)], fill=muted, width=1)
        slot = (plot_right - plot_left) / max(1, len(categories))
        label_style = {"size": 9, "color": "#%02X%02X%02X" % ink[:3], "align": "center", "anchor": "top"}
        for index, category in enumerate(categories):
            cx = plot_left + slot * (index + 0.5)
            self.text.draw(
                draw,
                (cx - slot / 2.0, plot_bottom + 2, cx + slot / 2.0, bottom - 1),
                [{"text": category}],
                label_style,
            )
        if kind in ("bar",):
            # horizontal bars: categories on the left, value along x
            for index, category in enumerate(categories):
                y0 = plot_top + (plot_bottom - plot_top) * index / max(1, len(categories))
                h = (plot_bottom - plot_top) / max(1, len(categories)) * 0.56
                total_w = plot_right - plot_left
                for series_index, group in enumerate(values):
                    if index >= len(group):
                        continue
                    bar_w = total_w * max(0.0, group[index]) / peak
                    bar_h = h / max(1, len(values))
                    y = y0 + bar_h * series_index
                    draw.rectangle(
                        [plot_left, y, plot_left + max(1, bar_w), y + max(1, bar_h)],
                        fill=over(colors[series_index], (255, 255, 255, 255)),
                    )
            return
        if kind in ("line", "area"):
            for series_index, group in enumerate(values):
                points = []
                for index, value in enumerate(group[: len(categories)]):
                    x = plot_left + slot * (index + 0.5)
                    y = plot_bottom - (plot_bottom - plot_top) * max(0.0, value) / peak
                    points.append((x, y))
                if len(points) < 2:
                    continue
                color = over(colors[series_index], (255, 255, 255, 255))
                if kind == "area":
                    polygon = [(plot_left, plot_bottom)] + points + [(points[-1][0], plot_bottom)]
                    draw.polygon(polygon, fill=mix(color, (255, 255, 255, 255), 0.72))
                draw.line(points, fill=color, width=max(2, int(round(self.px(0.02)))))
                for x, y in points:
                    r = max(2, int(round(self.px(0.035))))
                    draw.ellipse([x - r, y - r, x + r, y + r], fill=color)
            return
        # column (default)
        group_slot = slot * 0.72
        bar_w = group_slot / max(1, len(values))
        for series_index, group in enumerate(values):
            color = over(colors[series_index], (255, 255, 255, 255))
            for index, value in enumerate(group[: len(categories)]):
                cx = plot_left + slot * (index + 0.5) - group_slot / 2.0 + bar_w * series_index
                height = (plot_bottom - plot_top) * max(0.0, value) / peak
                draw.rectangle(
                    [cx, plot_bottom - height, cx + max(1, bar_w * 0.92), plot_bottom],
                    fill=color,
                )

    def draw_pie(self, draw, box, categories, group, colors, kind):
        left, top, right, bottom = box
        total = sum(max(0.0, v) for v in group)
        if total <= 0:
            return
        size = min(right - left, bottom - top)
        cx = left + (right - left) / 2.0
        cy = top + (bottom - top) / 2.0
        radius = size / 2.0 * 0.92
        start = -90.0
        for index, value in enumerate(group):
            sweep = 360.0 * max(0.0, value) / total
            color = parse_color(colors[index % len(colors)])
            draw.pieslice(
                [cx - radius, cy - radius, cx + radius, cy + radius],
                start=start,
                end=start + sweep,
                fill=color,
                outline=(255, 255, 255, 255),
            )
            start += sweep
        if kind == "doughnut":
            inner = radius * 0.58
            draw.ellipse([cx - inner, cy - inner, cx + inner, cy + inner], fill=(255, 255, 255, 255))


# ── CLI ──────────────────────────────────────────────────────────────────────


def parse_range(text, total):
    """Turn ``all`` / ``1,3-4`` into a list of 0-based indexes."""
    if not text or text.strip().lower() == "all":
        return list(range(total))
    picked = []
    for chunk in text.split(","):
        chunk = chunk.strip()
        if chunk == "":
            continue
        if "-" in chunk:
            head, _, tail = chunk.partition("-")
            try:
                start, end = int(head), int(tail)
            except ValueError:
                continue
            for one in range(start, end + 1):
                if 1 <= one <= total:
                    picked.append(one - 1)
        else:
            try:
                one = int(chunk)
            except ValueError:
                continue
            if 1 <= one <= total:
                picked.append(one - 1)
    return sorted(set(picked))


def render(deck_path, out_dir, width=1920, ranges="all", image_format="png", quality=88):
    started = time.time()
    with open(deck_path, "r", encoding="utf-8") as handle:
        deck = json.load(handle)
    slides = [s for s in (deck.get("slides") or []) if isinstance(s, dict)]
    if not slides:
        return {"ok": False, "engine": "snapshot", "error": "deck 没有幻灯片"}
    picked = parse_range(ranges, len(slides))
    if not picked:
        return {"ok": False, "engine": "snapshot", "error": "range-empty：没有选中任何页"}
    deck_dir = os.path.dirname(os.path.abspath(deck_path))
    renderer = SlideRenderer(deck, width, deck_dir)
    os.makedirs(out_dir, exist_ok=True)
    ext = "jpg" if image_format == "jpeg" else "png"
    pages = []
    for index in picked:
        slide = slides[index]
        image = renderer.render_slide(slide)
        name = "%02d.%s" % (index + 1, ext)
        target = os.path.join(out_dir, name)
        if ext == "jpg":
            image.save(target, format="JPEG", quality=int(quality), optimize=True)
        else:
            image.save(target, format="PNG", optimize=True)
        pages.append({
            "index": index,
            "page": index + 1,
            "file": name,
            "width": renderer.width,
            "height": renderer.height,
            "bytes": os.path.getsize(target),
            "hidden": slide.get("hidden") is True,
        })
    resolution = renderer.resolution
    return {
        "ok": True,
        "engine": "snapshot",
        "fidelity": "snapshot",
        "width": renderer.width,
        "height": renderer.height,
        "slideWidth": renderer.slide_w,
        "slideHeight": renderer.slide_h,
        "pages": pages,
        "fonts": {
            "cjk": resolution["cjk"],
            "source": resolution["source"],
            "path": resolution["regular"]["path"],
            "bold": resolution["bold"]["path"],
        },
        "warnings": renderer.warnings[:40] + renderer.text.warnings[:4],
        "ms": int((time.time() - started) * 1000),
    }


def main(argv):
    parser = argparse.ArgumentParser(add_help=True)
    parser.add_argument("deck")
    parser.add_argument("--out", required=True)
    parser.add_argument("--width", type=int, default=1920)
    parser.add_argument("--range", dest="ranges", default="all")
    parser.add_argument("--format", dest="image_format", default="png", choices=["png", "jpeg", "jpg"])
    parser.add_argument("--quality", type=int, default=88)
    try:
        args = parser.parse_args(argv[1:])
    except SystemExit:
        return 2
    try:
        report = render(
            args.deck,
            args.out,
            width=max(320, args.width),
            ranges=args.ranges,
            image_format="jpeg" if args.image_format in ("jpeg", "jpg") else "png",
            quality=max(30, min(100, args.quality)),
        )
    except Exception as exc:  # noqa: BLE001 - the host parses ok:false
        print(json.dumps({"ok": False, "engine": "snapshot", "error": str(exc)}, ensure_ascii=False))
        return 1
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
