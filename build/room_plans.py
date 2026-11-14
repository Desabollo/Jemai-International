"""Draws the four floor plans (survey + three rearrangement options) for the
bedroom shown in 'Room video.mp4'.

Geometry is reconstructed from the video: two single beds with their heads under
the curtained window, a 1.8 m wardrobe/shelving run on the opposite wall, an
entrance door and an en-suite door, two split-unit air conditioners, one standing
fan and a TV dresser parked in the door swing. Dimensions are ASSUMED (3.40 x
3.30 m) because the video carries no measurements - the study says so and asks
for three tape measurements before anything is bought.
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Arc, Circle, FancyArrowPatch

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "deliverables", "04_plans")
W, H = 3.40, 3.30

C_BED, C_BED_EDGE = "#ddd2c4", "#8a7663"
C_WARD, C_WARD_OPEN = "#6b5443", "#8b7563"
C_TV, C_STORE, C_FAN = "#3a3a3a", "#c9b79a", "#9fb7c9"
C_AIR, C_WARN, C_GOOD = "#1f7ac0", "#b03a2e", "#1f7a3c"


def rect(ax, x, y, w, h, fc, ec="#444444", lw=1.0, label=None, fs=7.5, tc="#222222", rot=0):
    ax.add_patch(Rectangle((x, y), w, h, facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3))
    if label:
        ax.text(x + w / 2, y + h / 2, label, ha="center", va="center", fontsize=fs,
                color=tc, zorder=4, rotation=rot, linespacing=1.2)


def bed(ax, x, y, w, h, head, label):
    rect(ax, x, y, w, h, C_BED, C_BED_EDGE, 1.2, label=label, fs=7.2)
    if head == "N":
        ax.add_patch(Rectangle((x + 0.09, y + h - 0.40), w - 0.18, 0.22, facecolor="white",
                               edgecolor=C_BED_EDGE, lw=0.8, zorder=4))
        ax.plot([x, x + w], [y + h - 0.02, y + h - 0.02], color="#4a3a2c", lw=2.6,
                zorder=5, solid_capstyle="butt")
    else:
        ax.add_patch(Rectangle((x + 0.09, y + 0.18), w - 0.18, 0.22, facecolor="white",
                               edgecolor=C_BED_EDGE, lw=0.8, zorder=4))
        ax.plot([x, x + w], [y + 0.02, y + 0.02], color="#4a3a2c", lw=2.6, zorder=5,
                solid_capstyle="butt")


def walls(ax):
    t = 0.12
    for (x0, y0, w, h) in [(-t, -t, W + 2 * t, t), (-t, H, W + 2 * t, t),
                           (-t, 0, t, H), (W, 0, t, H)]:
        ax.add_patch(Rectangle((x0, y0), w, h, facecolor="#ececec", edgecolor="#2f2f2f",
                               linewidth=1.3, zorder=2))
    ax.add_patch(Rectangle((0, 0), W, H, facecolor="#fcfbf8", edgecolor="none", zorder=1))


def window(ax, x, y, w, h, vertical=False):
    ax.add_patch(Rectangle((x, y), w, h, facecolor="white", edgecolor="none", zorder=6))
    if vertical:
        ax.plot([x + w / 2] * 2, [y, y + h], color="#2f6fa8", lw=2.4, zorder=7)
    else:
        ax.plot([x, x + w], [y + h / 2] * 2, color="#2f6fa8", lw=2.4, zorder=7)


def door(ax, hx, hy, r, t1, t2):
    ax.add_patch(Arc((hx, hy), 2 * r, 2 * r, theta1=t1, theta2=t2, edgecolor="#8a8a8a",
                     lw=0.9, linestyle=(0, (3, 2)), zorder=6))
    ax.add_patch(Circle((hx, hy), 0.03, facecolor="#555555", zorder=7))


def ac(ax, x, y, w, h, facing, label="AC"):
    ax.add_patch(Rectangle((x, y), w, h, facecolor="#e6edf3", edgecolor="#5d7183",
                           lw=0.9, zorder=9, hatch="////"))
    cx, cy = x + w / 2, y + h / 2
    ax.text(cx, cy, label, fontsize=5.6, ha="center", va="center", color="#33475a", zorder=10)
    if facing == "S":
        ax.add_patch(FancyArrowPatch((cx, y), (cx, y - 0.55), arrowstyle="-|>", mutation_scale=9,
                                     color="#5d7183", lw=1.0, zorder=9))
    else:
        ax.add_patch(FancyArrowPatch((x, cy), (x - 0.55, cy), arrowstyle="-|>", mutation_scale=9,
                                     color="#5d7183", lw=1.0, zorder=9))


def fan(ax, cx, cy, r=0.19):
    ax.add_patch(Circle((cx, cy), r, facecolor=C_FAN, edgecolor="#4c6472", lw=1.0, zorder=6))
    ax.plot([cx - r * 0.55, cx + r * 0.55], [cy, cy], color="#4c6472", lw=0.8, zorder=7)
    ax.plot([cx, cx], [cy - r * 0.55, cy + r * 0.55], color="#4c6472", lw=0.8, zorder=7)


def flow(ax, pts, color=C_AIR, lw=1.6, label=None, lpos=None, fs=6.4):
    for (x0, y0), (x1, y1) in zip(pts[:-1], pts[1:]):
        ax.add_patch(FancyArrowPatch((x0, y0), (x1, y1), arrowstyle="-|>", mutation_scale=12,
                                     color=color, lw=lw, linestyle=(0, (4.5, 2.5)), zorder=8,
                                     shrinkA=0, shrinkB=0))
    if label and lpos:
        ax.text(*lpos, label, fontsize=fs, color=color, ha="center", va="center", zorder=9,
                bbox=dict(boxstyle="round,pad=0.22", fc="white", ec=color, lw=0.5, alpha=0.95))


def flow_label(ax, x, y, text, color=C_AIR):
    ax.text(x, y, text, fontsize=6.2, color=color, ha="center", va="center", zorder=11,
            bbox=dict(boxstyle="round,pad=0.22", fc="white", ec=color, lw=0.4, alpha=0.94))


def marker(ax, x, y, n, color=C_WARN):
    """A numbered pin on the plan; the explanation sits in the key under it."""
    ax.add_patch(Circle((x, y), 0.105, facecolor=color, edgecolor="white", lw=0.9, zorder=12))
    ax.text(x, y - 0.005, str(n), fontsize=6.4, color="white", ha="center", va="center",
            weight="bold", zorder=13)


def pins(ax, items, color=C_AIR):
    """Draw the numbered pins only - the explanations are set as text in the report."""
    for n, text, x, y, col in items:
        marker(ax, x, y, n, col or color)


def shell(ax, title, subtitle):
    walls(ax)
    # North wall: window W1 + A/C 1 (west of the window, discharging south)
    window(ax, 0.95, H - 0.12, 1.60, 0.12)
    ac(ax, 0.20, H - 0.24, 0.66, 0.20, "S", "AC 1")
    # West wall: window W2 + en-suite door
    window(ax, -0.12, 1.75, 0.12, 1.20, vertical=True)
    ax.add_patch(Rectangle((-0.12, 0.35), 0.12, 0.80, facecolor="white", edgecolor="none", zorder=6))
    door(ax, 0.0, 0.35, 0.80, 0, 90)
    # South wall: entrance door, hinged at the east end, opening into the room
    ax.add_patch(Rectangle((2.30, -0.12), 0.90, 0.12, facecolor="white", edgecolor="none", zorder=6))
    door(ax, 3.20, 0.0, 0.90, 90, 90)
    # East wall: A/C 2 above the wardrobe
    ac(ax, W - 0.24, 1.30, 0.24, 0.80, "W", "AC 2")

    ax.set_title(f"{title}\n{subtitle}", fontsize=9.6, pad=6, loc="left")
    ax.set_xlim(-0.62, W + 0.60)
    ax.set_ylim(-0.72, H + 0.50)
    ax.set_aspect("equal")
    ax.axis("off")

    # dimensions
    ax.annotate("", xy=(W, -0.30), xytext=(0, -0.30),
                arrowprops=dict(arrowstyle="<->", color="#8c8c8c", lw=0.7))
    ax.text(W / 2, -0.38, "3.40 m", fontsize=6.2, ha="center", va="top", color="#8c8c8c")
    ax.annotate("", xy=(W + 0.34, H), xytext=(W + 0.34, 0),
                arrowprops=dict(arrowstyle="<->", color="#8c8c8c", lw=0.7))
    ax.text(W + 0.44, H / 2, "3.30 m", fontsize=6.2, va="center", rotation=90, color="#8c8c8c")
    ax.text(W / 2, H + 0.20, "W1  ·  window 1.60 m", fontsize=6.6, ha="center", color="#2f6fa8")
    ax.text(-0.30, 2.35, "W2\nwindow", fontsize=6.2, rotation=90, ha="center", va="center",
            color="#2f6fa8")
    ax.text(0.42, 0.62, "en-suite\ndoor", fontsize=6.0, ha="left", va="center", color="#7a7a7a")
    ax.text(2.44, 0.80, "entrance\ndoor 0.90 m", fontsize=6.0, ha="center", va="center", color="#7a7a7a")
    # scale bar
    ax.plot([0.0, 1.0], [-0.44, -0.44], color="#333333", lw=2.4, solid_capstyle="butt")
    ax.text(0.5, -0.50, "1 m", fontsize=6.4, ha="center", va="top", color="#333333")


def legend(ax):
    handles = [
        Rectangle((0, 0), 1, 1, facecolor=C_BED, edgecolor=C_BED_EDGE),
        Rectangle((0, 0), 1, 1, facecolor=C_WARD, edgecolor="#3c2e24"),
        Rectangle((0, 0), 1, 1, facecolor=C_TV, edgecolor="#111111"),
        Rectangle((0, 0), 1, 1, facecolor=C_STORE, edgecolor="#8a7a5f"),
        Circle((0, 0), 0.5, facecolor=C_FAN, edgecolor="#4c6472"),
    ]
    labels = ["bed", "wardrobe / shelving", "TV + dresser", "boxes / bench", "standing fan"]
    ax.legend(handles, labels, loc="upper left", bbox_to_anchor=(0.0, -0.028), ncol=5,
              fontsize=6.2, frameon=False, handlelength=0.9, columnspacing=1.1,
              handleheight=0.9)


def wardrobe(ax, open_label="open\nshelves"):
    rect(ax, W - 0.60, 0.90, 0.60, 0.60, C_WARD_OPEN, "#3c2e24", 1.1, label=open_label, fs=6.4)
    rect(ax, W - 0.60, 1.50, 0.60, 1.20, C_WARD, "#3c2e24", 1.1)
    ax.text(W - 0.30, 2.40, "WARDROBE", fontsize=6.6, ha="center", va="center", color="#f3ece4",
            zorder=6)


KEYS = {
    "existing": [
        (1, "the full-length curtain rests on the pillows — the 1.60 m window cannot be opened",
         1.95, 3.10, C_WARN),
        (2, "the TV dresser, 0.45 m deep and cluttered, sits inside the 0.90 m door swing",
         2.45, 0.30, C_WARN),
        (3, "two 0.55 m slots between the beds and the walls: too narrow to use, so things land "
            "on the floor", 0.60, 1.12, C_WARN),
        (4, "the open shelving is the only storage, so it overflows and clothes end up hung on doors",
         2.72, 1.95, C_WARN),
        (5, "the standing fan is boxed into a corner behind stacked boxes — the air has nowhere "
            "to go", 0.32, 2.16, C_WARN),
    ],
    "opt1": [
        (1, "beds pushed 0.55 m west: a continuous 0.90 m aisle appears between the beds and the "
            "wardrobe", 0.16, 2.60, C_AIR),
        (2, "dresser moves to the south-west corner, out of the door swing; the entrance is clear",
         0.98, 0.28, C_AIR),
        (3, "the curtain now hangs beside, not on, the beds — the east half of W1 can be opened",
         2.38, 3.12, C_AIR),
        (4, "fan moves to the south-east corner and drives air the length of the room and out of W1",
         3.02, 0.42, C_AIR),
    ],
    "opt2": [
        (1, "the bed head leaves the window wall: W1 is fully openable for the first time",
         1.72, 3.12, C_AIR),
        (2, "W2 is clear as well, so the two windows cross-ventilate the whole room",
         0.60, 2.35, C_AIR),
        (3, "dresser removed and the TV moved to a bracket: 0.5 m² of floor comes back",
         2.30, 0.35, C_AIR),
        (4, "a 1.2 m double on the same wall still leaves 1.5 m of clear floor — the compromise "
            "if two people share", 1.40, 1.10, C_AIR),
    ],
    "opt3": [
        (1, "beds turned into an L: both stay, and the 1.60 m window is now in front of open floor",
         1.25, 2.25, C_AIR),
        (2, "A/C 1 discharges into the room instead of onto the pillows; A/C 2 sweeps the aisle",
         0.55, 2.62, C_AIR),
        (3, "the dresser goes; the TV moves to a corner bracket, and 0.5 m² of floor comes back",
         2.72, 3.12, C_AIR),
        (4, "W2 sits behind BED 2 — keep it clear with a short blind rather than a full curtain",
         0.10, 2.10, C_WARN),
    ],
}


def plan_existing(path):
    fig, ax = plt.subplots(figsize=(6.4, 6.0), dpi=200)
    shell(ax, "EXISTING ARRANGEMENT — as filmed",
          "Beds under the window · dresser inside the door swing · storage overflow")
    bed(ax, 0.60, 1.40, 0.90, 1.90, "N", "BED 1")
    bed(ax, 1.50, 1.40, 0.90, 1.90, "N", "BED 2")
    wardrobe(ax)
    rect(ax, 1.60, 0.06, 1.05, 0.44, C_TV, "#111111", 1.0, label="TV on dresser", tc="white", fs=6.8)
    rect(ax, 0.05, 1.72, 0.50, 0.36, C_STORE, "#8a7a5f", 1.0, label="boxes", fs=6.2)
    fan(ax, 0.30, 2.55)

    marker(ax, 1.95, 3.10, 1)
    marker(ax, 2.45, 0.30, 2)
    marker(ax, 0.60, 1.12, 3)
    marker(ax, 2.72, 1.95, 4)
    marker(ax, 0.32, 2.16, 5)
    pins(ax, KEYS["existing"], C_WARN)
    legend(ax)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def plan_option1(path):
    fig, ax = plt.subplots(figsize=(6.4, 6.0), dpi=200)
    shell(ax, "OPTION 1 — ‘CLEAR THE AISLE’",
          "Space and airflow for almost no spend · both beds stay")
    bed(ax, 0.05, 1.42, 0.90, 1.88, "N", "BED 1")
    bed(ax, 0.95, 1.42, 0.90, 1.88, "N", "BED 2")
    wardrobe(ax)
    rect(ax, 0.05, 0.06, 1.05, 0.44, C_TV, "#111111", 1.0, label="TV + dresser", tc="white", fs=6.8)
    fan(ax, 3.02, 0.42)

    ax.add_patch(Rectangle((1.85, 0.62), 0.92, H - 0.92, facecolor="#eaf4fb",
                           edgecolor=C_AIR, lw=0.9, linestyle=(0, (3, 3)), zorder=2))
    ax.text(2.31, 1.06, "0.90 m\nclear aisle", fontsize=6.6, color=C_AIR, ha="center",
            va="bottom", zorder=5, linespacing=1.2)
    flow(ax, [(2.94, 0.62), (2.62, 1.40), (2.40, 2.30), (2.05, 3.02)], lw=1.6)
    flow(ax, [(0.06, 2.28), (0.72, 2.86), (1.45, 3.02), (2.28, 3.02)], lw=1.1)
    flow_label(ax, 1.48, 1.02, "fan → up the aisle → out of W1")
    pins(ax, KEYS["opt1"], C_AIR)
    legend(ax)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def plan_option2(path):
    fig, ax = plt.subplots(figsize=(6.4, 6.0), dpi=200)
    shell(ax, "OPTION 2 — ‘ONE BED, REAL SPACE’",
          "Floor-space first · second bed out, or both beds replaced by one 1.20 m bed")
    bed(ax, 0.95, 0.16, 0.90, 1.88, "S", "BED")
    wardrobe(ax)
    rect(ax, 2.58, H - 0.40, 0.78, 0.32, C_TV, "#111111", 1.0, label="TV on bracket", tc="white", fs=6.6)
    rect(ax, 0.05, 0.06, 0.74, 0.40, C_STORE, "#8a7a5f", 1.0, label="bench /\nboxes", fs=6.2)
    fan(ax, 2.98, 0.52)

    ax.add_patch(Rectangle((1.88, 0.10), 0.92, H - 0.55, facecolor="#eaf4fb",
                           edgecolor=C_AIR, lw=0.9, linestyle=(0, (3, 3)), zorder=2))
    ax.text(2.34, 2.30, "1.9 m² of\nclear floor", fontsize=6.8, color=C_AIR, ha="center",
            va="center", zorder=5, linespacing=1.2)
    flow(ax, [(2.92, 0.62), (2.40, 1.55), (1.95, 2.55), (1.60, 3.02)], lw=1.5)
    flow(ax, [(0.06, 2.35), (0.58, 2.92), (1.32, 3.02)], lw=1.2)
    flow_label(ax, 0.50, 1.15, "fan → across the\nfree floor → out of W1")
    pins(ax, KEYS["opt2"], C_AIR)
    legend(ax)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def plan_option3(path):
    fig, ax = plt.subplots(figsize=(6.4, 6.0), dpi=200)
    shell(ax, "OPTION 3 — ‘L-SHAPE, BIG WINDOW FREE’",
          "Airflow first · both beds stay · the 1.60 m window becomes usable")
    bed(ax, 0.95, 0.16, 0.90, 1.88, "S", "BED 1")
    bed(ax, 0.05, 1.42, 0.90, 1.88, "N", "BED 2")
    wardrobe(ax)
    rect(ax, 2.72, H - 0.42, 0.62, 0.34, C_TV, "#111111", 1.0, label="TV", tc="white", fs=6.8)
    fan(ax, 2.52, 0.48)

    ax.add_patch(Rectangle((1.88, 0.10), 0.92, H - 0.55, facecolor="#eaf4fb",
                           edgecolor=C_AIR, lw=0.9, linestyle=(0, (3, 3)), zorder=2))
    ax.add_patch(Rectangle((0.95, 2.05), 0.92, H - 2.50, facecolor="#eaf4fb",
                           edgecolor=C_AIR, lw=0.9, linestyle=(0, (3, 3)), zorder=2))
    ax.text(2.34, 1.95, "0.95 m\naisle", fontsize=6.6, color=C_AIR, ha="center", zorder=5,
            linespacing=1.2)
    ax.text(1.41, 2.70, "free floor under W1", fontsize=6.3, color=C_AIR, ha="center", zorder=5)
    flow(ax, [(2.48, 0.62), (2.36, 1.55), (2.12, 2.45), (1.85, 2.98)], lw=1.5)
    flow_label(ax, 1.62, 3.14, "air → out of W1")
    pins(ax, KEYS["opt3"], C_AIR)
    legend(ax)
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    plan_existing(os.path.join(OUT, "plan_0_existing.png"))
    plan_option1(os.path.join(OUT, "plan_1_clear_aisle.png"))
    plan_option2(os.path.join(OUT, "plan_2_one_bed.png"))
    plan_option3(os.path.join(OUT, "plan_3_l_shape.png"))
    print("plans written to", os.path.abspath(OUT))
