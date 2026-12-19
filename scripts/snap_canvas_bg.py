"""Snap exterior near-background pixels of illustrations to an exact slide hex.

Eliminates faint rectangular box seams when placing generated flat-editorial
illustrations onto tinted or white Canva / PowerPoint slides. Uses border-seeded
BFS flood fill so light or white highlights INSIDE the artwork (cars, shirts,
documents, clouds) remain untouched.

Dependencies: Pillow (already included in requirements.txt).

Examples:
    python scripts/snap_canvas_bg.py --input cover.jpg --output cover_seamless.png --hex "#edf6f9"
    python scripts/snap_canvas_bg.py --input spot.png --output spot_clear.png --transparent --tolerance 24
"""

from __future__ import annotations

import argparse
import collections
import pathlib
import sys

from PIL import Image


def parse_hex_rgb(hex_str: str) -> tuple[int, int, int]:
    cleaned = hex_str.strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(ch * 2 for ch in cleaned)
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color: {hex_str!r} (expected #RRGGBB)")
    return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)


def _color_dist_sq(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> int:
    dr = c1[0] - c2[0]
    dg = c1[1] - c2[1]
    db = c1[2] - c2[2]
    return dr * dr + dg * dg + db * db


def _estimate_border_color(px, w: int, h: int) -> tuple[int, int, int]:
    """Median RGB across image corners and border midpoints."""
    coords = [
        (0, 0),
        (w - 1, 0),
        (0, h - 1),
        (w - 1, h - 1),
        (w // 2, 0),
        (w // 2, h - 1),
        (0, h // 2),
        (w - 1, h // 2),
    ]
    rs, gs, bs = [], [], []
    for x, y in coords:
        r, g, b = px[x, y][:3]
        rs.append(r)
        gs.append(g)
        bs.append(b)
    rs.sort()
    gs.sort()
    bs.sort()
    mid = len(coords) // 2
    return rs[mid], gs[mid], bs[mid]


def snap_exterior_background(
    src_path: pathlib.Path,
    dst_path: pathlib.Path,
    target_rgb: tuple[int, int, int] | None = None,
    transparent: bool = False,
    tolerance: int = 22,
    sample_ref_rgb: tuple[int, int, int] | None = None,
    crop_pad: int | None = None,
) -> dict[str, int | float | str]:
    """Flood-fill exterior pixels matching border color to exact target_rgb or alpha=0."""
    if not transparent and target_rgb is None:
        raise ValueError("Specify either target_rgb (--hex) or --transparent")

    img = Image.open(src_path).convert("RGBA")
    w, h = img.size
    px = img.load()

    ref_rgb = sample_ref_rgb if sample_ref_rgb is not None else _estimate_border_color(px, w, h)
    tol_sq = tolerance * tolerance

    visited = bytearray(w * h)
    queue: collections.deque[tuple[int, int]] = collections.deque()

    def _try_seed(x: int, y: int) -> None:
        idx = y * w + x
        if visited[idx]:
            return
        r, g, b, _a = px[x, y]
        if _color_dist_sq((r, g, b), ref_rgb) <= tol_sq:
            visited[idx] = 1
            queue.append((x, y))

    for x in range(w):
        _try_seed(x, 0)
        _try_seed(x, h - 1)
    for y in range(h):
        _try_seed(0, y)
        _try_seed(w - 1, y)

    replacement = (0, 0, 0, 0) if transparent else (target_rgb[0], target_rgb[1], target_rgb[2], 255)
    snapped = 0
    while queue:
        x, y = queue.popleft()
        px[x, y] = replacement
        snapped += 1
        if x > 0:
            _try_seed(x - 1, y)
        if x + 1 < w:
            _try_seed(x + 1, y)
        if y > 0:
            _try_seed(x, y - 1)
        if y + 1 < h:
            _try_seed(x, y + 1)

    if crop_pad is not None and crop_pad >= 0:
        min_x, min_y, max_x, max_y = w, h, -1, -1
        for y in range(h):
            row_off = y * w
            for x in range(w):
                if not visited[row_off + x]:
                    if x < min_x:
                        min_x = x
                    if x > max_x:
                        max_x = x
                    if y < min_y:
                        min_y = y
                    if y > max_y:
                        max_y = y
        if max_x >= min_x and max_y >= min_y:
            l = max(0, min_x - crop_pad)
            t = max(0, min_y - crop_pad)
            r = min(w, max_x + 1 + crop_pad)
            b = min(h, max_y + 1 + crop_pad)
            img = img.crop((l, t, r, b))

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    if transparent:
        img.save(dst_path, format="PNG")
    else:
        img.convert("RGB").save(dst_path, format="PNG")

    pct = round(100.0 * snapped / max(1, w * h), 2)
    return {
        "input": str(src_path),
        "output": str(dst_path),
        "orig_size": f"{w}x{h}",
        "final_size": f"{img.size[0]}x{img.size[1]}",
        "ref_rgb": f"#{ref_rgb[0]:02x}{ref_rgb[1]:02x}{ref_rgb[2]:02x}",
        "snapped_pixels": snapped,
        "snapped_pct": pct,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Snap exterior illustration background pixels to exact slide canvas hex (or transparent)."
    )
    parser.add_argument("--input", "-i", required=True, help="Input image path (.png/.jpg/.webp)")
    parser.add_argument("--output", "-o", required=True, help="Output PNG path")
    parser.add_argument("--hex", dest="target_hex", default=None, help="Target canvas hex color (e.g. #edf6f9)")
    parser.add_argument("--transparent", action="store_true", help="Output transparent exterior PNG instead of hex fill")
    parser.add_argument("--tolerance", type=int, default=22, help="Euclidean RGB distance tolerance from border color (default: 22)")
    parser.add_argument("--sample-hex", default=None, help="Optional reference background hex to match instead of auto-detecting border")
    parser.add_argument("--crop-pad", type=int, default=None, help="Optional pixel padding to trim excess outer canvas margin")
    args = parser.parse_args(argv)

    if not args.transparent and not args.target_hex:
        parser.error("Provide --hex <#RRGGBB> or --transparent.")

    src = pathlib.Path(args.input)
    if not src.exists():
        print(f"[ERROR] Input file not found: {src}", file=sys.stderr)
        return 1

    target_rgb = parse_hex_rgb(args.target_hex) if args.target_hex else None
    sample_rgb = parse_hex_rgb(args.sample_hex) if args.sample_hex else None

    stats = snap_exterior_background(
        src_path=src,
        dst_path=pathlib.Path(args.output),
        target_rgb=target_rgb,
        transparent=args.transparent,
        tolerance=max(0, args.tolerance),
        sample_ref_rgb=sample_rgb,
        crop_pad=args.crop_pad,
    )
    print(
        f"[OK] {stats['output']} | {stats['orig_size']} -> {stats['final_size']} | "
        f"ref={stats['ref_rgb']} | snapped={stats['snapped_pct']}% ({stats['snapped_pixels']} px)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
