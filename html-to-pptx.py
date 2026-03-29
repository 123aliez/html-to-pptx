#!/usr/bin/env python3
import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse
from urllib.request import Request, urlopen

from bs4 import BeautifulSoup
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, MSO_VERTICAL_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


CHROME_CANDIDATES = [
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
]
PX_PER_INCH = 96.0
DEFAULT_REVEAL_CONFIG = {"width": 1150, "height": 700, "margin": 0.1}


LAYOUT_SNIPPET = r"""
<script>
function rgbToHex(value) {
    if (!value) return null;
    if (value === 'transparent') return null;
    const match = value.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([0-9.]+))?\)/i);
    if (!match) return value.startsWith('#') ? value : null;
    if (match[4] !== undefined && parseFloat(match[4]) === 0) return null;
    return '#' + match.slice(1, 4).map((v) => Number(v).toString(16).padStart(2, '0')).join('');
}
function parsePx(value) {
    const num = parseFloat(value || '0');
    return Number.isFinite(num) ? num : 0;
}
function round2(num) {
    return Math.round(num * 100) / 100;
}
function rectData(rect, baseRect) {
    return {
        x: round2(rect.left - baseRect.left),
        y: round2(rect.top - baseRect.top),
        w: round2(rect.width),
        h: round2(rect.height),
    };
}
function isVisible(el) {
    if (!el) return false;
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden' || parseFloat(style.opacity || '1') === 0) {
        return false;
    }
    const rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
}
function normalizeRuns(paragraphs) {
    return paragraphs
        .map((runs) => {
            const merged = [];
            for (const run of runs) {
                if (!run.text) continue;
                const text = run.text.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ');
                if (!text.trim()) {
                    if (merged.length && !merged[merged.length - 1].text.endsWith(' ')) {
                        merged[merged.length - 1].text += ' ';
                    }
                    continue;
                }
                const payload = { ...run, text };
                const last = merged[merged.length - 1];
                if (last && last.bold === payload.bold && last.italic === payload.italic && last.underline === payload.underline && last.strikethrough === payload.strikethrough && last.href === payload.href && last.color === payload.color) {
                    last.text += payload.text;
                } else {
                    merged.push(payload);
                }
            }
            if (merged.length) {
                merged[0].text = merged[0].text.replace(/^\s+/, '');
                merged[merged.length - 1].text = merged[merged.length - 1].text.replace(/\s+$/, '');
            }
            return merged.filter((run) => run.text);
        })
        .filter((runs) => runs.length);
}
function extractRuns(root) {
    const paragraphs = [[]];
    let current = paragraphs[0];
    function walk(node, inherited) {
        if (node.nodeType === Node.TEXT_NODE) {
            const raw = node.textContent || '';
            if (!raw.trim() && !raw.includes('\u00a0')) return;
            current.push({
                text: raw,
                bold: inherited.bold,
                italic: inherited.italic,
                underline: inherited.underline,
                strikethrough: inherited.strikethrough,
                href: inherited.href || null,
                color: inherited.color,
            });
            return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const tag = node.tagName.toLowerCase();
        if (tag === 'ul' || tag === 'ol') return;
        if (node.classList && node.classList.contains('sec-tag')) return;
        if (tag === 'br') {
            if (current.length) {
                paragraphs.push([]);
                current = paragraphs[paragraphs.length - 1];
            }
            return;
        }
        const style = window.getComputedStyle(node);
        const next = {
            bold: inherited.bold || tag === 'strong' || tag === 'b' || parseInt(style.fontWeight || '400', 10) >= 600,
            italic: inherited.italic || tag === 'em' || tag === 'i' || style.fontStyle === 'italic',
            underline: inherited.underline || tag === 'u',
            strikethrough: inherited.strikethrough || tag === 'del' || tag === 's' || tag === 'strike',
            href: tag === 'a' ? (node.getAttribute('href') || inherited.href) : inherited.href,
            color: rgbToHex(style.color) || inherited.color,
        };
        for (const child of node.childNodes) {
            walk(child, next);
        }
    }
    const baseStyle = window.getComputedStyle(root);
    walk(root, {
        bold: parseInt(baseStyle.fontWeight || '400', 10) >= 600,
        italic: baseStyle.fontStyle === 'italic',
        underline: false,
        strikethrough: false,
        href: null,
        color: rgbToHex(baseStyle.color),
    });
    return normalizeRuns(paragraphs);
}
function listMarker(el) {
    if (!el || el.tagName.toLowerCase() !== 'li' || !el.parentElement) return '';
    const parentTag = el.parentElement.tagName.toLowerCase();
    if (parentTag === 'ol') {
        const items = Array.from(el.parentElement.children).filter((child) => child.tagName && child.tagName.toLowerCase() === 'li');
        const index = items.indexOf(el);
        return `${index + 1}. `;
    }
    return '• ';
}
function collectTable(el, baseRect, order) {
    const rect = el.getBoundingClientRect();
    const domRows = Array.from(el.rows || []);
    const numRows = domRows.length;
    const grid = [];
    let numCols = 0;
    for (let r = 0; r < numRows; r++) {
        if (!grid[r]) grid[r] = [];
        let colIdx = 0;
        for (const cell of domRows[r].cells) {
            while (grid[r][colIdx]) colIdx++;
            const rs = cell.rowSpan || 1;
            const cs = cell.colSpan || 1;
            for (let dr = 0; dr < rs; dr++) {
                for (let dc = 0; dc < cs; dc++) {
                    if (!grid[r + dr]) grid[r + dr] = [];
                    grid[r + dr][colIdx + dc] = { originRow: r, originCol: colIdx, isOrigin: dr === 0 && dc === 0, cell: dr === 0 && dc === 0 ? cell : null, rowspan: rs, colspan: cs };
                }
            }
            numCols = Math.max(numCols, colIdx + cs);
            colIdx += cs;
        }
    }
    const rows = [];
    for (let r = 0; r < numRows; r++) {
        const rowEl = domRows[r];
        const rowRect = rowEl.getBoundingClientRect();
        const cells = [];
        for (let c = 0; c < numCols; c++) {
            const info = grid[r] && grid[r][c];
            if (!info || !info.isOrigin) continue;
            const cell = info.cell;
            const cellRect = cell.getBoundingClientRect();
            const style = window.getComputedStyle(cell);
            cells.push({
                gridRow: r,
                gridCol: c,
                rowspan: info.rowspan,
                colspan: info.colspan,
                rect: rectData(cellRect, baseRect),
                header: cell.tagName.toLowerCase() === 'th',
                align: style.textAlign || 'left',
                background: rgbToHex(style.backgroundColor) || rgbToHex(window.getComputedStyle(cell.parentElement).backgroundColor),
                fontFamily: (style.fontFamily || '').split(',')[0].replace(/["']/g, '').trim(),
                fontSize: round2(parsePx(style.fontSize)),
                lineHeight: round2(parsePx(style.lineHeight)),
                runs: extractRuns(cell),
            });
        }
        rows.push({ rect: rectData(rowRect, baseRect), cells });
    }
    return {
        type: 'table',
        order,
        rect: rectData(rect, baseRect),
        gridCols: numCols,
        rows,
    };
}
function collectText(el, baseRect, order) {
    const rect = el.getBoundingClientRect();
    const style = window.getComputedStyle(el);
    let payloadRect = rectData(rect, baseRect);
    if (el.tagName.toLowerCase() === 'li') {
        const nestedList = el.querySelector(':scope > ul, :scope > ol');
        if (nestedList) {
            const nestedRect = nestedList.getBoundingClientRect();
            const ownHeight = Math.max(20, round2(nestedRect.top - rect.top));
            payloadRect = { x: payloadRect.x, y: payloadRect.y, w: payloadRect.w, h: ownHeight };
        }
    }
    const secTag = el.querySelector(':scope > .sec-tag');
    if (secTag && el.tagName.toLowerCase() === 'h2') {
        const tagRect = secTag.getBoundingClientRect();
        const shift = Math.max(0, round2(tagRect.right - rect.left + 12));
        payloadRect = {
            x: round2(payloadRect.x + shift),
            y: payloadRect.y,
            w: round2(Math.max(0, payloadRect.w - shift)),
            h: payloadRect.h,
        };
    }
    return {
        type: 'text',
        order,
        tag: el.tagName.toLowerCase(),
        rect: payloadRect,
        align: style.textAlign || 'left',
        fontFamily: (style.fontFamily || '').split(',')[0].replace(/["']/g, '').trim(),
        fontSize: round2(parsePx(style.fontSize)),
        color: rgbToHex(style.color),
        lineHeight: round2(parsePx(style.lineHeight)),
        borderBottomWidth: round2(parsePx(style.borderBottomWidth)),
        borderBottomColor: rgbToHex(style.borderBottomColor),
        background: rgbToHex(style.backgroundColor),
        marker: listMarker(el),
        paragraphs: extractRuns(el),
    };
}
function collectShape(el, baseRect, order) {
    const rect = el.getBoundingClientRect();
    const style = window.getComputedStyle(el);
    return {
        type: 'shape',
        order,
        tag: el.tagName.toLowerCase(),
        classes: Array.from(el.classList),
        rect: rectData(rect, baseRect),
        background: rgbToHex(style.backgroundColor),
        borderColor: rgbToHex(style.borderColor),
        borderWidth: round2(parsePx(style.borderWidth)),
        borderStyle: style.borderStyle || 'solid',
        radius: round2(parsePx(style.borderRadius)),
        topBorderColor: rgbToHex(style.borderTopColor),
        topBorderWidth: round2(parsePx(style.borderTopWidth)),
        text: el.classList.contains('sec-tag') ? el.textContent.trim() : '',
        textColor: el.classList.contains('sec-tag') ? rgbToHex(style.color) : null,
        fontFamily: el.classList.contains('sec-tag') ? (style.fontFamily || '').split(',')[0].replace(/["']/g, '').trim() : '',
        fontSize: el.classList.contains('sec-tag') ? round2(parsePx(style.fontSize)) : 0,
    };
}
function collectImage(el, baseRect, order) {
    const rect = el.getBoundingClientRect();
    return {
        type: 'image',
        order,
        rect: rectData(rect, baseRect),
        src: el.getAttribute('src') || '',
        resolvedSrc: el.currentSrc || el.src || '',
        alt: el.getAttribute('alt') || '',
    };
}
function collectSlideLayout(slideIndex) {
    const allSections = document.querySelectorAll('.reveal .slides > section');
    const slide = allSections[slideIndex] || document.querySelector('.slides section.present') || document.querySelector('.slides section');
    const baseRect = slide.getBoundingClientRect();
    const revealEl = document.querySelector('.reveal');
    const bodyBg = rgbToHex(window.getComputedStyle(document.body).backgroundColor);
    const revealBg = revealEl ? rgbToHex(window.getComputedStyle(revealEl).backgroundColor) : null;
    const slideBg = rgbToHex(window.getComputedStyle(slide).backgroundColor);
    const background = slideBg || revealBg || bodyBg || null;
    const elements = [];
    let order = 0;
    slide.querySelectorAll('*').forEach((el) => {
        if (!isVisible(el)) return;
        if (el.closest('table') && !el.matches('table')) return;
        if (el.matches('div.box, div.img-placeholder, hr, span.sec-tag')) {
            elements.push(collectShape(el, baseRect, order++));
            return;
        }
        if (el.matches('table')) {
            elements.push(collectTable(el, baseRect, order++));
            return;
        }
        if (el.matches('img')) {
            elements.push(collectImage(el, baseRect, order++));
            return;
        }
        if (el.matches('h1, h2, h3, h4, p, li, blockquote')) {
            elements.push(collectText(el, baseRect, order++));
        }
    });
    return {
        slideIndex,
        slideWidth: round2(baseRect.width),
        slideHeight: round2(baseRect.height),
        background,
        elements,
    };
}
function emitLayoutJson() {
    const slideIndex = __EXPORT_SLIDE_INDEX__;
    const waitMs = __EXPORT_WAIT_MS__;
    const render = () => {
        window.setTimeout(() => {
            const payload = collectSlideLayout(slideIndex);
            document.body.innerHTML = `<pre id="layout">${JSON.stringify(payload)}</pre>`;
        }, waitMs);
    };
    Reveal.on('ready', render);
}
Reveal.initialize({
    controls: false,
    progress: false,
    center: false,
    hash: true,
    transition: 'none',
    slideNumber: false,
    width: __REVEAL_WIDTH__,
    height: __REVEAL_HEIGHT__,
    margin: __REVEAL_MARGIN__,
});
emitLayoutJson();
</script>
"""


def find_chrome():
    for path in CHROME_CANDIDATES:
        if path.exists():
            return path
    raise FileNotFoundError("Chrome/Edge not found")


def px_to_inches(px):
    return Inches(px / PX_PER_INCH)


def px_to_pt(px):
    return Pt(px * 72.0 / PX_PER_INCH)


def color_from_hex(value):
    if not value or not isinstance(value, str) or not value.startswith("#") or len(value) != 7:
        return None
    return RGBColor(int(value[1:3], 16), int(value[3:5], 16), int(value[5:7], 16))


def align_from_css(value):
    value = (value or "").lower()
    if value == "center":
        return PP_ALIGN.CENTER
    if value == "right":
        return PP_ALIGN.RIGHT
    if value == "justify":
        return PP_ALIGN.JUSTIFY
    return PP_ALIGN.LEFT


def ppt_font_name(value):
    name = (value or "").strip().lower()
    if "helvetica" in name or "source sans" in name:
        return "Arial"
    return value or "Arial"


def text_scale_for_tag(tag: str, element: dict) -> float:
    rect = element.get("rect") or {}
    width = float(rect.get("w") or 0)
    if tag == "h1":
        return 0.8
    if tag == "h2":
        return 0.8
    if tag in {"h3", "h4"}:
        return 0.86
    if tag == "li":
        if width and width < 420:
            return 0.62
        if width and width < 760:
            return 0.68
        return 0.72
    if tag == "p":
        if width and width < 420:
            return 0.74
        if width and width < 760:
            return 0.8
        return 0.86
    return 0.82


def textbox_height_px(element) -> float:
    rect = element["rect"]
    tag = element.get("tag")
    if tag == "li":
        return max(float(rect["h"]) * 1.02, 18.0)
    if tag == "p":
        return max(float(rect["h"]) * 1.06, 22.0)
    paragraphs = max(1, len(element.get("paragraphs") or []))
    font_size = float(element.get("fontSize") or 16)
    line_height = float(element.get("lineHeight") or (font_size * 1.35))
    estimated = line_height * paragraphs * 1.18
    if tag in {"h1", "h2"}:
        estimated *= 1.08
    return max(float(rect["h"]), estimated)


def table_text_scale(cell: dict) -> float:
    if cell.get("header"):
        return 0.9
    return 0.88


def decode_file_url(value):
    if not value:
        return None
    if value.startswith("file:///"):
        parsed = urlparse(value)
        return Path(unquote(parsed.path.lstrip("/"))).resolve()
    path = Path(value)
    return path.resolve() if path.exists() else None


def extract_reveal_config(src_html: Path):
    content = src_html.read_text(encoding="utf-8")
    config = dict(DEFAULT_REVEAL_CONFIG)
    init_match = re.search(r"Reveal\.initialize\(\s*\{([\s\S]*?)\}\s*\)", content)
    if not init_match:
        return config
    init_block = init_match.group(1)
    width_match = re.search(r"\bwidth\s*:\s*(\d+(?:\.\d+)?)", init_block)
    height_match = re.search(r"\bheight\s*:\s*(\d+(?:\.\d+)?)", init_block)
    margin_match = re.search(r"\bmargin\s*:\s*(\d+(?:\.\d+)?)", init_block)
    if width_match:
        config["width"] = float(width_match.group(1))
    if height_match:
        config["height"] = float(height_match.group(1))
    if margin_match:
        config["margin"] = float(margin_match.group(1))
    return config


def fetch_text_resource(url: str) -> str:
    parsed = urlparse(url)
    if parsed.scheme in ("", "file"):
        path = decode_file_url(url) if parsed.scheme == "file" else Path(url)
        if path and path.exists():
            return path.read_text(encoding="utf-8")
        raise FileNotFoundError(url)
    with urlopen(url, timeout=20) as response:
        charset = response.headers.get_content_charset() or "utf-8"
        return response.read().decode(charset, errors="replace")


def rewrite_css_urls(css_text: str, css_url: str) -> str:
    def replace(match):
        raw = match.group(1).strip().strip("\"'")
        if not raw or raw.startswith("data:") or raw.startswith("#"):
            return f"url('{raw}')"
        absolute = urljoin(css_url, raw)
        return f"url('{absolute}')"

    return re.sub(r"url\(([^)]+)\)", replace, css_text)


def inline_stylesheets(soup: BeautifulSoup, base_url: str):
    for link in list(soup.find_all("link", rel=lambda value: value and "stylesheet" in str(value).lower())):
        href = link.get("href")
        if not href:
            continue
        css_url = urljoin(base_url, href)
        try:
            css_text = fetch_text_resource(css_url)
        except Exception as exc:
            print(f"Warning: failed to inline stylesheet {href}: {exc}", flush=True)
            continue
        style_tag = soup.new_tag("style")
        style_tag.string = rewrite_css_urls(css_text, css_url)
        link.replace_with(style_tag)


def build_layout_snippet(reveal_config):
    return (
        LAYOUT_SNIPPET
        .replace("__REVEAL_WIDTH__", str(reveal_config["width"]))
        .replace("__REVEAL_HEIGHT__", str(reveal_config["height"]))
        .replace("__REVEAL_MARGIN__", str(reveal_config["margin"]))
    )


def build_generic_layout_snippet(reveal_config):
    snippet = build_layout_snippet(reveal_config)
    generic_tail = """
document.addEventListener('DOMContentLoaded', () => {
    const slide = document.querySelector('.slides section');
    if (slide) slide.classList.add('present');
    const payload = collectSlideLayout(0);
    document.body.innerHTML = `<pre id="layout">${JSON.stringify(payload)}</pre>`;
});
</script>
"""
    return re.sub(
        r"Reveal\.initialize\(\{[\s\S]*?emitLayoutJson\(\);\s*</script>",
        generic_tail,
        snippet,
        count=1,
    )


def build_export_html(src_html: Path, temp_dir: Path, reveal_config) -> Path:
    content = src_html.read_text(encoding="utf-8")
    updated, replacements = re.subn(
        r"<script>[\s\S]*?Reveal\.initialize\([\s\S]*?</script>",
        lambda _match: build_layout_snippet(reveal_config),
        content,
        count=1,
    )
    generic_mode = replacements != 1
    soup = BeautifulSoup(updated if not generic_mode else content, "html.parser")
    head = soup.head
    if head is None:
        raise RuntimeError("HTML is missing a <head> element")

    base_href = src_html.parent.resolve().as_uri() + "/"
    if not head.find("base"):
        base_tag = soup.new_tag("base", href=base_href)
        head.insert(0, base_tag)

    inline_stylesheets(soup, base_href)

    export_style = soup.new_tag("style")
    if generic_mode:
        export_style.string = f"""
html, body {{
    margin: 0 !important;
    background: #ffffff !important;
}}
.reveal .controls,
.reveal .progress,
.reveal .slide-number {{
    display: none !important;
}}
.reveal .slides section {{
    transition: none !important;
}}
* {{
    animation: none !important;
    caret-color: transparent !important;
}}
.reveal {{
    width: {int(round(reveal_config["width"]))}px;
    min-height: {int(round(reveal_config["height"]))}px;
    margin: 0 auto;
    background: #ffffff;
}}
.reveal .slides {{
    width: 100%;
}}
.reveal .slides section {{
    box-sizing: border-box;
    width: 100%;
    min-height: {int(round(reveal_config["height"]))}px;
}}
.fragment {{
    opacity: 1 !important;
    visibility: visible !important;
    transform: none !important;
}}
"""
    else:
        export_style.string = """
.reveal .controls,
.reveal .progress,
.reveal .slide-number {
    display: none !important;
}
.reveal .slides section {
    transition: none !important;
}
.reveal .slides > section {
    display: block !important;
    opacity: 1 !important;
    visibility: visible !important;
}
* {
    animation: none !important;
    caret-color: transparent !important;
}
.fragment {
    opacity: 1 !important;
    visibility: visible !important;
    transform: none !important;
}
"""
    head.append(export_style)

    if generic_mode:
        body = soup.body
        if body is None:
            raise RuntimeError("HTML is missing a <body> element")

        reveal = soup.new_tag("div", attrs={"class": "reveal"})
        slides = soup.new_tag("div", attrs={"class": "slides"})
        section = soup.new_tag(
            "section",
            attrs={
                "class": "present",
                "style": (
                    f"padding: 32px 48px; width: {int(round(reveal_config['width']))}px; "
                    f"min-height: {int(round(reveal_config['height']))}px; background: #ffffff;"
                ),
            },
        )
        for child in list(body.contents):
            section.append(child.extract())
        slides.append(section)
        reveal.append(slides)
        body.append(reveal)
        body.append(BeautifulSoup(build_generic_layout_snippet(reveal_config), "html.parser"))

    out = temp_dir / "source_export.html"
    out.write_text(str(soup), encoding="utf-8")
    return out


def count_slides(src_html: Path) -> int:
    soup = BeautifulSoup(src_html.read_text(encoding="utf-8"), "html.parser")
    slides_div = soup.find("div", class_="slides")
    sections = (slides_div or soup).find_all("section", recursive=False)
    return len(sections) if sections else 1


def dump_layout(chrome: Path, html_path: Path, slide_index: int, reveal_config):
    window_width = max(800, int(round(reveal_config["width"])))
    window_height = max(600, int(round(reveal_config["height"])))
    template = html_path.read_text(encoding="utf-8")
    for wait_ms in (400, 1200, 2500):
        slide_content = (
            template
            .replace("__EXPORT_SLIDE_INDEX__", str(slide_index))
            .replace("__EXPORT_WAIT_MS__", str(wait_ms))
        )
        slide_html = html_path.parent / f"slide_{slide_index}.html"
        slide_html.write_text(slide_content, encoding="utf-8")
        url = f"file:///{slide_html.as_posix()}"
        cmd = [
            str(chrome),
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            f"--window-size={window_width},{window_height}",
            "--virtual-time-budget=8000",
            "--dump-dom",
            url,
        ]
        result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", check=True)
        soup = BeautifulSoup(result.stdout, "html.parser")
        payload = soup.find("pre", id="layout")
        if payload is not None:
            return json.loads(payload.get_text())
    raise RuntimeError(f"layout payload missing for slide {slide_index}")


def add_textbox(slide, element):
    rect = element["rect"]
    if rect["w"] <= 1 or rect["h"] <= 1 or not element.get("paragraphs"):
        return
    box_height = textbox_height_px(element)
    marker = element.get("marker") or ""
    if element.get("tag") == "li" and marker:
        bullet_box = slide.shapes.add_textbox(
            px_to_inches(max(0, rect["x"] - 24)),
            px_to_inches(rect["y"]),
            px_to_inches(22),
            px_to_inches(box_height),
        )
        bullet_frame = bullet_box.text_frame
        bullet_frame.clear()
        bullet_frame.word_wrap = False
        bullet_frame.margin_left = 0
        bullet_frame.margin_right = 0
        bullet_frame.margin_top = 0
        bullet_frame.margin_bottom = 0
        bullet_frame.vertical_anchor = MSO_VERTICAL_ANCHOR.TOP
        bullet_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        bullet_para = bullet_frame.paragraphs[0]
        bullet_para.alignment = PP_ALIGN.RIGHT
        bullet_run = bullet_para.add_run()
        bullet_run.text = marker.strip()
        bullet_run.font.name = "Arial"
        bullet_run.font.size = px_to_pt((element.get("fontSize") or 16) * 0.72)
        bullet_color = color_from_hex(element.get("color"))
        if bullet_color:
            bullet_run.font.color.rgb = bullet_color

    bg_color = color_from_hex(element.get("background"))
    if bg_color:
        bg_shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            px_to_inches(rect["x"]),
            px_to_inches(rect["y"]),
            px_to_inches(rect["w"]),
            px_to_inches(box_height),
        )
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = bg_color
        bg_shape.line.fill.background()

    shape = slide.shapes.add_textbox(
        px_to_inches(rect["x"]),
        px_to_inches(rect["y"]),
        px_to_inches(rect["w"]),
        px_to_inches(box_height),
    )
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    frame.vertical_anchor = MSO_VERTICAL_ANCHOR.TOP
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    scale = text_scale_for_tag(element.get("tag") or "", element)
    font_size = (element.get("fontSize") or 16) * scale
    font_color = color_from_hex(element.get("color"))
    font_name = ppt_font_name(element.get("fontFamily"))

    for idx, runs in enumerate(element["paragraphs"]):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        para.alignment = align_from_css(element.get("align"))
        for item in runs:
            run = para.add_run()
            run.text = item["text"]
            run.font.name = font_name
            run.font.size = px_to_pt(font_size)
            run.font.bold = bool(item.get("bold"))
            run.font.italic = bool(item.get("italic"))
            if item.get("underline"):
                run.font.underline = True
            if item.get("strikethrough"):
                rPr = run._r.get_or_add_rPr()
                rPr.set("strike", "sngStrike")
            if item.get("href"):
                run.hyperlink.address = item["href"]
            run_color = color_from_hex(item.get("color")) or font_color
            if run_color:
                run.font.color.rgb = run_color

    if element.get("tag") == "h2" and element.get("borderBottomWidth", 0) > 0:
        line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            px_to_inches(rect["x"]),
            px_to_inches(rect["y"] + rect["h"] - element["borderBottomWidth"]),
            px_to_inches(rect["w"]),
            px_to_inches(max(1.0, element["borderBottomWidth"])),
        )
        line.fill.solid()
        line.fill.fore_color.rgb = color_from_hex(element.get("borderBottomColor")) or RGBColor(0xEC, 0xF0, 0xF1)
        line.line.fill.background()


def add_shape(slide, element):
    rect = element["rect"]
    if rect["w"] <= 1 or rect["h"] <= 1:
        return
    classes = set(element.get("classes") or [])
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if element.get("radius", 0) > 0 or "sec-tag" in classes else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type,
        px_to_inches(rect["x"]),
        px_to_inches(rect["y"]),
        px_to_inches(rect["w"]),
        px_to_inches(rect["h"]),
    )
    fill_color = color_from_hex(element.get("background"))
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    line_color = color_from_hex(element.get("borderColor"))
    if line_color and element.get("borderWidth", 0) > 0:
        shape.line.color.rgb = line_color
        shape.line.width = px_to_pt(element["borderWidth"])
        if element.get("borderStyle") == "dashed":
            shape.line.dash_style = 4
    else:
        shape.line.fill.background()
    top_color = color_from_hex(element.get("topBorderColor"))
    if top_color and element.get("topBorderWidth", 0) > element.get("borderWidth", 0):
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            px_to_inches(rect["x"]),
            px_to_inches(rect["y"]),
            px_to_inches(rect["w"]),
            px_to_inches(max(1.5, element["topBorderWidth"])),
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = top_color
        bar.line.fill.background()
    if "sec-tag" in classes and element.get("text"):
        frame = shape.text_frame
        frame.clear()
        frame.margin_left = 0
        frame.margin_right = 0
        frame.margin_top = 0
        frame.margin_bottom = 0
        para = frame.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = element["text"]
        run.font.name = ppt_font_name(element.get("fontFamily"))
        run.font.size = px_to_pt((element.get("fontSize") or 14) * 0.72)
        run.font.bold = True
        text_color = color_from_hex(element.get("textColor"))
        if text_color:
            run.font.color.rgb = text_color


def download_image(url, temp_dir):
    try:
        parsed = urlparse(url)
        ext = Path(parsed.path).suffix or ".png"
        name = hashlib.md5(url.encode()).hexdigest() + ext
        local = Path(temp_dir) / name
        if local.exists():
            return local
        req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urlopen(req, timeout=15) as resp:
            local.write_bytes(resp.read())
        return local
    except Exception as exc:
        print(f"Warning: failed to download image {url}: {exc}", flush=True)
        return None


def add_image(slide, element, temp_dir=None):
    src = element.get("resolvedSrc") or element.get("src") or ""
    path = decode_file_url(src)
    if not path or not path.exists():
        if temp_dir and src.startswith(("http://", "https://")):
            path = download_image(src, temp_dir)
        if not path or not path.exists():
            return
    rect = element["rect"]
    slide.shapes.add_picture(
        str(path),
        px_to_inches(rect["x"]),
        px_to_inches(rect["y"]),
        px_to_inches(rect["w"]),
        px_to_inches(rect["h"]),
    )


def add_table(slide, element):
    rows = element.get("rows") or []
    if not rows:
        return
    rect = element["rect"]
    num_rows = len(rows)
    num_cols = element.get("gridCols") or max(len(row["cells"]) for row in rows)
    table_shape = slide.shapes.add_table(
        num_rows,
        num_cols,
        px_to_inches(rect["x"]),
        px_to_inches(rect["y"]),
        px_to_inches(rect["w"]),
        px_to_inches(rect["h"]),
    )
    table = table_shape.table

    # Determine column widths from cells with colspan=1
    col_widths = [None] * num_cols
    for row in rows:
        for cell in row["cells"]:
            if cell.get("colspan", 1) == 1:
                gc = cell.get("gridCol", 0)
                if gc < num_cols and col_widths[gc] is None:
                    col_widths[gc] = cell["rect"]["w"]
    known_w = sum(w for w in col_widths if w is not None)
    unknown = sum(1 for w in col_widths if w is None)
    default_w = max(1, (rect["w"] - known_w) / max(1, unknown)) if unknown else rect["w"] / max(1, num_cols)
    for i in range(num_cols):
        table.columns[i].width = px_to_inches(col_widths[i] or default_w)

    for row_idx, row in enumerate(rows):
        table.rows[row_idx].height = px_to_inches(row["rect"]["h"])

    # Merge cells first
    for row in rows:
        for cell in row["cells"]:
            rs = cell.get("rowspan", 1)
            cs = cell.get("colspan", 1)
            gr = cell.get("gridRow", 0)
            gc = cell.get("gridCol", 0)
            if rs > 1 or cs > 1:
                end_r = min(gr + rs - 1, num_rows - 1)
                end_c = min(gc + cs - 1, num_cols - 1)
                table.cell(gr, gc).merge(table.cell(end_r, end_c))

    # Fill content
    for row in rows:
        for cell in row["cells"]:
            gr = cell.get("gridRow", 0)
            gc = cell.get("gridCol", 0)
            target = table.cell(gr, gc)
            target.text = ""
            frame = target.text_frame
            frame.clear()
            frame.word_wrap = True
            frame.margin_left = 0
            frame.margin_right = 0
            frame.margin_top = 0
            frame.margin_bottom = 0
            target.fill.solid()
            bg = color_from_hex(cell.get("background")) or RGBColor(0xFF, 0xFF, 0xFF)
            target.fill.fore_color.rgb = bg
            for para_idx, runs in enumerate(cell.get("runs") or []):
                para = frame.paragraphs[0] if para_idx == 0 else frame.add_paragraph()
                para.alignment = align_from_css(cell.get("align"))
                cell_line_height = float(cell.get("lineHeight") or 0)
                if cell_line_height > 0:
                    para.line_spacing = px_to_pt(cell_line_height * 0.92)
                for run_data in runs:
                    run = para.add_run()
                    run.text = run_data["text"]
                    run.font.name = ppt_font_name(cell.get("fontFamily"))
                    cell_font_size = float(cell.get("fontSize") or 16) * table_text_scale(cell)
                    run.font.size = px_to_pt(cell_font_size)
                    run.font.bold = bool(run_data.get("bold")) or cell.get("header")
                    run.font.italic = bool(run_data.get("italic"))
                    if run_data.get("underline"):
                        run.font.underline = True
                    if run_data.get("strikethrough"):
                        rPr = run._r.get_or_add_rPr()
                        rPr.set("strike", "sngStrike")
                    run_color = color_from_hex(run_data.get("color")) or RGBColor(0x22, 0x22, 0x22)
                    run.font.color.rgb = run_color


def build_presentation(layouts, output_path, temp_dir=None):
    prs = Presentation()
    prs.slide_width = px_to_inches(layouts[0]["slideWidth"])
    prs.slide_height = px_to_inches(layouts[0]["slideHeight"])
    total = len(layouts)
    for idx, layout in enumerate(layouts, start=1):
        print(f"[2/2] Writing slide {idx}/{total}", flush=True)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg_color = color_from_hex(layout.get("background"))
        if bg_color and bg_color != RGBColor(0xFF, 0xFF, 0xFF):
            bg_fill = slide.background.fill
            bg_fill.solid()
            bg_fill.fore_color.rgb = bg_color
        for element in sorted(layout["elements"], key=lambda item: item["order"]):
            if element["type"] == "shape":
                add_shape(slide, element)
            elif element["type"] == "table":
                add_table(slide, element)
            elif element["type"] == "image":
                add_image(slide, element, temp_dir)
            elif element["type"] == "text":
                add_textbox(slide, element)
    prs.save(str(output_path))


def main():
    parser = argparse.ArgumentParser(description="Generate a high-fidelity editable PPTX from a reveal.js-style HTML file")
    parser.add_argument("input_html", help="Path to the source HTML")
    parser.add_argument("-o", "--output", required=True, help="Path to the output PPTX")
    args = parser.parse_args()

    chrome = find_chrome()
    input_html = Path(args.input_html).resolve()
    raw_output = Path(args.output)
    if raw_output.exists() and raw_output.is_dir():
        output = (raw_output / f"{input_html.stem}-enhanced-editable.pptx").resolve()
    elif raw_output.suffix.lower() != ".pptx" and not raw_output.exists():
        output = (raw_output / f"{input_html.stem}-enhanced-editable.pptx").resolve()
    else:
        output = raw_output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)

    temp_dir = Path(tempfile.mkdtemp(prefix="html_to_pptx_"))
    try:
        reveal_config = extract_reveal_config(input_html)
        print(
            f"Reveal size: {int(round(reveal_config['width']))}x{int(round(reveal_config['height']))}, "
            f"margin={reveal_config['margin']}",
            flush=True,
        )
        export_html = build_export_html(input_html, temp_dir, reveal_config)
        slide_count = count_slides(input_html)
        print(f"Found {slide_count} slides", flush=True)
        layouts = []
        for idx in range(slide_count):
            print(f"[1/2] Reading layout {idx + 1}/{slide_count}", flush=True)
            layouts.append(dump_layout(chrome, export_html, idx, reveal_config))
        build_presentation(layouts, output, temp_dir)
        print(f"Done: {output}", flush=True)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


if __name__ == "__main__":
    main()
