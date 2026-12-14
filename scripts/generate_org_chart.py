#!/usr/bin/env python3
"""Generate a clean, authoritative serif organizational chart PNG (matching PKN STAN reports)."""
from __future__ import annotations

import argparse
import textwrap
from pathlib import Path
import matplotlib.pyplot as plt
import matplotlib.patches as patches


def build_org_chart(top_box: str, mid_box: str, children: list[str], out_path: Path, staff_box: str | None = None) -> None:
    plt.rcParams["font.family"] = "serif"
    plt.rcParams["font.serif"] = ["Times New Roman", "DejaVu Serif"]
    fig, ax = plt.subplots(figsize=(9.6, 5.2), dpi=240)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.4)
    ax.axis("off")

    def draw_rect(x: float, y: float, w: float, h: float, text: str, bold: bool = False, wrap_w: int = 24) -> None:
        rect = patches.Rectangle(
            (x - w / 2, y - h / 2),
            w,
            h,
            linewidth=1.15,
            edgecolor="#000000",
            facecolor="#FFFFFF",
        )
        ax.add_patch(rect)
        wrapped = textwrap.fill(text, width=wrap_w)
        ax.text(x, y, wrapped, ha="center", va="center", fontsize=8.8, fontweight="bold" if bold else "normal", color="#000000", linespacing=1.2)

    # Top unit (e.g., Direktorat PKP)
    draw_rect(5.0, 5.55, 4.6, 0.78, top_box, bold=True, wrap_w=42)

    # Vertical trunk down to children rail
    if mid_box:
        ax.plot([5.0, 5.0], [5.16, 4.45], color="#000000", lw=1.15)
        draw_rect(5.0, 4.05, 4.4, 0.78, mid_box, bold=True, wrap_w=40)
        stem_top = 3.66
    else:
        stem_top = 5.16

    if staff_box:
        staff_y = (stem_top + 2.35) / 2 + 0.15
        draw_rect(3.1, staff_y, 2.3, 0.72, staff_box, wrap_w=20)
        ax.plot([4.25, 5.0], [staff_y, staff_y], color="#000000", lw=1.15)

    n = max(len(children), 1)
    xs = [5.0] if n == 1 else [1.1 + i * (7.8 / (n - 1)) for i in range(n)]
    rail_y = 2.25
    ax.plot([5.0, 5.0], [stem_top, rail_y], color="#000000", lw=1.15)
    if n > 1:
        ax.plot([xs[0], xs[-1]], [rail_y, rail_y], color="#000000", lw=1.15)

    box_w = min(2.05, 8.2 / n - 0.12)
    wrap_w = 15 if n >= 5 else 18
    for x, ch in zip(xs, children):
        ax.plot([x, x], [rail_y, 1.75], color="#000000", lw=1.15)
        draw_rect(x, 1.18, box_w, 1.14, ch, wrap_w=wrap_w)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    plt.tight_layout(pad=0.15)
    plt.savefig(out_path, dpi=240, facecolor="white")
    plt.close(fig)


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate serif square-box Bab II Organizational Chart PNG")
    parser.add_argument("--top", required=True)
    parser.add_argument("--mid", default="")
    parser.add_argument("--staff", default=None)
    parser.add_argument("--children", nargs="+", required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    build_org_chart(args.top, args.mid, args.children, args.output, staff_box=args.staff)
    print(f"ORG_CHART_OK: {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
