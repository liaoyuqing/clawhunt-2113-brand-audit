"""WCAG 2.1 对比度计算（含 alpha 合成）。审计与复测共用同一实现。"""
from __future__ import annotations

import re


def parse_color(value: str):
    """把 rgb()/rgba()/#hex 解析为 (r, g, b, a)，分量 0-255，a 为 0-1。"""
    value = value.strip()
    if value.startswith("#"):
        h = value[1:]
        if len(h) == 3:
            h = "".join(c * 2 for c in h)
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        a = int(h[6:8], 16) / 255 if len(h) == 8 else 1.0
        return (r, g, b, a)
    m = re.match(r"rgba?\(([^)]+)\)", value)
    if not m:
        raise ValueError(f"unsupported color: {value}")
    parts = [p.strip() for p in m.group(1).replace("/", " ").split(",") if p.strip()]
    r, g, b = (float(parts[0]), float(parts[1]), float(parts[2]))
    a = float(parts[3]) if len(parts) > 3 else 1.0
    return (r, g, b, a)


def composite(fg, bg):
    """把 fg（可带 alpha）合成到不透明 bg 上，返回 (r, g, b)。"""
    r, g, b, a = fg
    br, bg_, bb = bg
    return (r * a + br * (1 - a), g * a + bg_ * (1 - a), b * a + bb * (1 - a))


def relative_luminance(rgb) -> float:
    def channel(c: float) -> float:
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = rgb[:3]
    return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)


def contrast_ratio(fg_rgba, bg_rgb) -> float:
    """WCAG 2.1 相对亮度公式：(L1+0.05)/(L2+0.05)，保留 2 位小数由调用方处理。"""
    fg = composite(fg_rgba, bg_rgb)
    l1 = relative_luminance(fg)
    l2 = relative_luminance(bg_rgb)
    if l1 < l2:
        l1, l2 = l2, l1
    return (l1 + 0.05) / (l2 + 0.05)


def blend_stack(stack):
    """stack 为元素到根依次取到的背景色（CSS 顺序）；从根向元素合成，返回不透明底色。"""
    base = (255.0, 255.0, 255.0)
    for color in reversed(stack):
        rgba = parse_color(color)
        base = composite(rgba, base)
    return base


def is_large_text(font_size_px: float, font_weight: int) -> bool:
    """规范 10.1：>=24px，或 >=18.66px 且字重 >=600。"""
    return font_size_px >= 24 or (font_size_px >= 18.66 and font_weight >= 600)


def required_ratio(font_size_px: float, font_weight: int) -> float:
    return 3.0 if is_large_text(font_size_px, font_weight) else 4.5


def evaluate(fg: str, bg_stack, font_size_px: float, font_weight: int):
    bg = blend_stack(bg_stack)
    ratio = contrast_ratio(parse_color(fg), bg)
    req = required_ratio(font_size_px, font_weight)
    return {
        "ratio": round(ratio, 2),
        "required": req,
        "large": is_large_text(font_size_px, font_weight),
        "background": "#%02X%02X%02X" % tuple(int(round(c)) for c in bg),
        "pass": ratio + 1e-9 >= req,
    }


def normalize_hex(value: str) -> str:
    r, g, b, _ = parse_color(value)
    return "#%02X%02X%02X" % (int(round(r)), int(round(g)), int(round(b)))
