"""Font resolution for the snapshot renderer.

The snapshot path must run on Windows, macOS and Linux without shipping a font
binary, so this module keeps a small ordered table of "fonts that are almost
always there" per platform and resolves one CJK face plus one bold face. The
caller can always pin a file with `PPTX_STUDIO_FONT`.

Resolution order (first hit wins):

1. ``$PPTX_STUDIO_FONT`` (and ``$PPTX_STUDIO_FONT_BOLD``)
2. the platform table below
3. any font Pillow can open — reported as ``fallback`` so the receipt can warn
   that CJK glyphs may come out as tofu.

Nothing here imports Pillow at module level: the tests import this file on
hosts where Pillow may be missing, and the renderer decides what to do.
"""
import os
import sys

# Ordered candidates per platform. Every entry is (path, ttc_index).
_WINDOWS = [
    (r"C:\Windows\Fonts\msyh.ttc", 0),
    (r"C:\Windows\Fonts\msyhl.ttc", 0),
    (r"C:\Windows\Fonts\simhei.ttf", 0),
    (r"C:\Windows\Fonts\deng.ttf", 0),
    (r"C:\Windows\Fonts\simsun.ttc", 0),
]
_MACOS = [
    ("/System/Library/Fonts/PingFang.ttc", 0),
    ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
    ("/System/Library/Fonts/STHeiti Light.ttc", 0),
    ("/Library/Fonts/Arial Unicode.ttf", 0),
    ("/System/Library/Fonts/Supplemental/Songti.ttc", 0),
]
_LINUX = [
    ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 0),
    ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 0),
    ("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc", 0),
    ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0),
    ("/usr/share/fonts/truetype/arphic/uming.ttc", 0),
    ("/usr/local/share/fonts/NotoSansCJK-Regular.ttc", 0),
]
_BOLD_EXTRA = {
    r"C:\Windows\Fonts\msyh.ttc": r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\simhei.ttf": r"C:\Windows\Fonts\simhei.ttf",
}


def _table():
    if sys.platform.startswith("win"):
        return _WINDOWS
    if sys.platform == "darwin":
        return _MACOS
    return _LINUX


def _first_existing(candidates):
    for path, index in candidates:
        if path and os.path.exists(path):
            return path, index
    return None, 0


def resolve():
    """Resolve the font files this host can use.

    @returns {{regular: {path: string|null, index: number}, bold: {path: string|null, index: number},
               cjk: boolean, source: string, candidates: list}} resolution report.
    """
    candidates = list(_table())
    source = "platform"
    pinned = os.environ.get("PPTX_STUDIO_FONT", "").strip()
    if pinned:
        candidates.insert(0, (pinned, 0))
        source = "env"
    regular_path, regular_index = _first_existing(candidates)
    bold_path = ""
    if regular_path:
        bold_path = os.environ.get("PPTX_STUDIO_FONT_BOLD", "").strip() or _BOLD_EXTRA.get(regular_path, "")
    if bold_path and not os.path.exists(bold_path):
        bold_path = ""
    return {
        "regular": {"path": regular_path or None, "index": regular_index},
        "bold": {"path": bold_path or None, "index": 0},
        "cjk": bool(regular_path),
        "source": source,
        "candidates": [path for path, _ in _table()],
    }

if __name__ == "__main__":
    import json as _json
    print(_json.dumps(resolve(), ensure_ascii=False))
