#!/usr/bin/env python3
"""
Floor plans for the Jemai staff bedroom study.

All working dimensions are in INCHES, taken from the room as surveyed by the
occupant:

    room      168 x 120 in          14 ft x 10 ft
    bed        72 x 72 in           6 ft x 6 ft, one only
    wardrobe   84 x 22 in, 90 high  7 ft run
    window     54 in, one only, on the wall opposite the entrance door
    AC         32 in wide, on the window wall, beside the window
    TV stand   36 x 16 in
    entrance   32 in, opens into the room, hinged on the east jamb
    bathroom   32 in, west of the entrance door, opens away from the bedroom

Orientation: +x runs west -> east, +y runs south (door wall) -> north (window
wall). The window wall is straight ahead as you come in, the wardrobe wall is
on your left, the door swing is on your right.
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Circle, Arc, Polygon, FancyArrowPatch
import matplotlib.patheffects as pe

IN = 0.0254                      # inches -> metres
W, H = 168.0, 120.0              # room, inches

WIN = (84.0, 138.0)              # window on the north wall
AC = (52.0, 84.0)                # AC on the north wall, west of the window
DOOR = (132.0, 164.0)            # entrance door opening on the south wall
BATH = (88.0, 120.0)             # bathroom door opening on the south wall
BED = 72.0
WARD = (84.0, 22.0)              # length, depth

NAVY = "#1f3a5f"
C_FURN = "#8d6b4b"
C_BED = "#d9c3a5"
C_WARD = "#5c4033"
C_DARK = "#2b2b2b"
C_AIR = "#2f7fb5"
C_WARN = "#b03a2e"
C_WALL = "#4a4a4a"
C_GHOST = "#9a9a9a"


# --------------------------------------------------------------------------- #
# primitives (all arguments in inches, converted to metres here)
# --------------------------------------------------------------------------- #
def rect(ax, x, y, w, h, fc, ec="#3a3a3a", lw=0.9, z=3, alpha=1.0, hatch=None):
    ax.add_patch(Rectangle((x * IN, y * IN), w * IN, h * IN, facecolor=fc,
                           edgecolor=ec, lw=lw, zorder=z, alpha=alpha, hatch=hatch))


def walls(ax):
    t = 5.0                                   # wall thickness, inches
    for x, y, w, h in ((-t, -t, W + 2 * t, t), (-t, H, W + 2 * t, t),
                       (-t, -t, t, H + 2 * t), (W, -t, t, H + 2 * t)):
        ax.add_patch(Rectangle((x * IN, y * IN), w * IN, h * IN,
                               facecolor="#d6d2c9", edgecolor=C_WALL, lw=1.1, zorder=2))


def opening(ax, x0, x1, wall, depth=5.0):
    """Cut a gap in a wall and mark the reveal."""
    y = H if wall == "north" else 0.0
    ax.add_patch(Rectangle((x0 * IN, (y + (0.4 if wall == "north" else -depth - 0.4)) * IN),
                           (x1 - x0) * IN, (depth - 0.8) * IN,
                           facecolor="white", edgecolor=C_WALL, lw=0.9, zorder=2.5))


def window(ax):
    x0, x1 = WIN
    ax.add_patch(Rectangle((x0 * IN, (H + 0.7) * IN), (x1 - x0) * IN, 3.6 * IN,
                           facecolor="white", edgecolor=C_AIR, lw=1.6, zorder=9))
    for k in range(1, 4):
        x = x0 + (x1 - x0) * k / 4.0
        ax.plot([x * IN, x * IN], [(H + 0.7) * IN, (H + 4.3) * IN],
                color=C_AIR, lw=0.8, zorder=9)
    ax.text(((x0 + x1) / 2) * IN, (H + 6.5) * IN, "WINDOW 54 in — the only one",
            fontsize=5.9, ha="center", va="bottom", color=C_AIR, zorder=9)


def door_swing(ax, x0, x1, hinge="east", colour=C_GHOST):
    r = x1 - x0
    hx = x1 if hinge == "east" else x0
    start = 0.0 if hinge == "east" else 90.0
    ax.add_patch(Arc((hx * IN, 0), 2 * r * IN, 2 * r * IN, angle=0,
                     theta1=start, theta2=start + 90, color=colour, lw=0.9,
                     ls=(0, (3, 2)), zorder=5))
    # the leaf, shown half open
    lx = hx + (-r * 0.7 if hinge == "east" else r * 0.7)
    ax.plot([hx * IN, lx * IN], [0, r * 0.7 * IN], color=C_DARK, lw=2.6, zorder=6,
            solid_capstyle="butt")


def bath_door(ax):
    x0, x1 = BATH
    opening(ax, x0, x1, "south")
    ax.text((x0 + x1) / 2 * IN, -7.5 * IN, "bathroom\ndoor", fontsize=5.8,
            ha="center", va="top", color="#555555", linespacing=1.25)


def entrance(ax):
    x0, x1 = DOOR
    opening(ax, x0, x1, "south")
    door_swing(ax, x0, x1, "east")
    ax.text((x0 + x1) / 2 * IN, -7.5 * IN, "entrance door 32 in\nopens into the room",
            fontsize=5.8, ha="center", va="top", color="#555555", linespacing=1.25)


def ac(ax):
    x0, x1 = AC
    ax.add_patch(Rectangle((x0 * IN, (H - 6) * IN), (x1 - x0) * IN, 6 * IN,
                           facecolor="white", edgecolor="#6f6f6f", lw=0.9,
                           hatch="///", zorder=10))
    ax.text(((x0 + x1) / 2) * IN, (H - 3) * IN, "AC", fontsize=5.4, ha="center",
            va="center", color="#4a4a4a", zorder=11)


def bed(ax, x, y, w=BED, h=BED, head=None, label="BED 72 × 72 in"):
    rect(ax, x, y, w, h, C_BED, ec="#7a5c3e", lw=1.1, z=4)
    # headboard
    if head == "north":
        rect(ax, x, y + h - 3, w, 3, "#7a5c3e", ec="#5d452f", lw=0.8, z=5)
    elif head == "south":
        rect(ax, x, y, w, 3, "#7a5c3e", ec="#5d452f", lw=0.8, z=5)
    elif head == "east":
        rect(ax, x + w - 3, y, 3, h, "#7a5c3e", ec="#5d452f", lw=0.8, z=5)
    elif head == "west":
        rect(ax, x, y, 3, h, "#7a5c3e", ec="#5d452f", lw=0.8, z=5)
    ax.text((x + w / 2) * IN, (y + h / 2) * IN, label, fontsize=6.2,
            ha="center", va="center", color="#4a3622", zorder=7, linespacing=1.3)


def wardrobe(ax, x, y, w=WARD[0], h=WARD[1], label="WARDROBE\n84 × 22 in, 90 in high"):
    rect(ax, x, y, w, h, C_WARD, ec="#3a2820", lw=1.1, z=4)
    ax.plot([(x + w * 0.62) * IN, (x + w * 0.62) * IN], [y * IN, (y + h) * IN],
            color="#c9b8a8", lw=0.8, zorder=5)
    if h > w:
        ax.text((x + w / 2) * IN, (y + h / 2) * IN, "WARDROBE\n84 × 22 in",
                fontsize=5.6, rotation=90, ha="center", va="center", color="white",
                zorder=7, linespacing=1.2)
    else:
        ax.text((x + w / 2) * IN, (y + h / 2) * IN, label, fontsize=5.6,
                ha="center", va="center", color="white", zorder=7, linespacing=1.2)


def tv(ax, x, y, w=36, h=16, facing="north"):
    rect(ax, x, y, w, h, C_DARK, ec="#111111", lw=0.9, z=4)
    ax.text((x + w / 2) * IN, (y + h / 2) * IN, "TV", fontsize=5.6,
            ha="center", va="center", color="white", zorder=7)


def tv_bracket(ax, wall, y0, y1, label="TV on bracket"):
    """A wall-mounted TV, drawn as a short thick line on the wall."""
    if wall == "east":
        ax.plot([(W - 1.5) * IN, (W - 1.5) * IN], [y0 * IN, y1 * IN],
                color=C_DARK, lw=2.6, zorder=6, solid_capstyle="butt")
        ax.annotate(label, xy=((W - 1.5) * IN, (y0 + y1) / 2 * IN),
                    xytext=((W - 16) * IN, (y0 + y1) / 2 * IN),
                    fontsize=5.6, color="#222222", va="center", ha="right",
                    arrowprops=dict(arrowstyle="-", color="#888888", lw=0.6))
    elif wall == "south":
        ax.plot([y0 * IN, y1 * IN], [1.5 * IN, 1.5 * IN], color=C_DARK, lw=2.6,
                zorder=6, solid_capstyle="butt")
        ax.annotate(label, xy=((y0 + y1) / 2 * IN, 1.5 * IN),
                    xytext=((y0 + y1) / 2 * IN, 14 * IN),
                    fontsize=5.6, color="#222222", ha="center", va="bottom",
                    arrowprops=dict(arrowstyle="-", color="#888888", lw=0.6))


def fan(ax, x, y, r=9.0, label="fan", lx=None, ly=None, ha="center"):
    ax.add_patch(Circle((x * IN, y * IN), r * IN, facecolor="#cfe3ef",
                        edgecolor=C_AIR, lw=1.0, zorder=5))
    ax.add_patch(Circle((x * IN, y * IN), r * 0.28 * IN, facecolor=C_AIR,
                        edgecolor="none", zorder=6, alpha=0.85))
    ax.text((lx if lx is not None else x) * IN,
            (ly if ly is not None else y - r - 5) * IN, label, fontsize=5.6,
            ha=ha, va="center" if ly is not None else "top", color=C_AIR)


def flow(ax, pts, colour=C_AIR, lw=1.3, ls=(0, (4, 2.6))):
    for i in range(len(pts) - 1):
        ax.add_patch(FancyArrowPatch(pts[i], pts[i + 1], arrowstyle="-|>",
                                     mutation_scale=8, color=colour, lw=lw,
                                     linestyle=ls, zorder=8,
                                     shrinkA=0, shrinkB=0))


def flow_label(ax, x, y, text, ha="left", va="bottom", colour=C_AIR):
    ax.text(x * IN, y * IN, text, fontsize=5.7, color=colour, ha=ha, va=va,
            zorder=9, linespacing=1.25,
            path_effects=[pe.withStroke(linewidth=2.2, foreground="white")])


def marker(ax, x, y, n, colour=C_AIR):
    ax.add_patch(Circle((x * IN, y * IN), 6.2 * IN, facecolor=colour,
                        edgecolor="white", lw=1.0, zorder=12))
    ax.text(x * IN, y * IN, str(n), fontsize=6.4, ha="center", va="center",
            color="white", zorder=13, fontweight="bold")


def pins(ax, items):
    for n, text, x, y, col in items:
        marker(ax, x, y, n, col)


def shell(ax, title, subtitle=None):
    ax.set_aspect("equal")
    ax.set_xlim(-11 * IN, (W + 8) * IN)
    ax.set_ylim(-20 * IN, (H + 15) * IN)
    ax.axis("off")
    walls(ax)
    window(ax)
    ac(ax)
    entrance(ax)
    bath_door(ax)
    # overall dimensions
    ax.annotate("", xy=(-8 * IN, -13 * IN), xytext=(-8 * IN, (H - 13) * IN),
                arrowprops=dict(arrowstyle="<|-|>", color="#777777", lw=0.7))
    ax.text(-8.6 * IN, (H / 2 - 13) * IN, "120 in  (10 ft)", fontsize=6.0,
            rotation=90, ha="center", va="center", color="#666666")
    ax.annotate("", xy=(0, -16 * IN), xytext=(W * IN, -16 * IN),
                arrowprops=dict(arrowstyle="<|-|>", color="#777777", lw=0.7))
    ax.text(W / 2 * IN, -19.4 * IN, "168 in  (14 ft)", fontsize=6.0,
            ha="center", va="top", color="#666666")
    # scale bar
    ax.plot([0, 39.37 * IN], [H * IN + 9 * IN] * 2, color="#333333", lw=2.2,
            solid_capstyle="butt")
    ax.text(39.37 / 2 * IN, (H + 10.5) * IN, "1 m", fontsize=5.8, ha="center",
            va="bottom", color="#333333")
    fig = plt.gcf()
    fig.text(0.012, 0.965, title, fontsize=9.6, fontweight="bold", color=NAVY,
             va="top", ha="left", transform=fig.transFigure)
    if subtitle:
        fig.text(0.012, 0.915, subtitle, fontsize=7.2, color="#333333", va="top",
                 ha="left", transform=fig.transFigure)


def legend(ax):
    from matplotlib.patches import Patch
    handles = [Patch(facecolor=C_BED, edgecolor="#7a5c3e", label="bed"),
               Patch(facecolor=C_WARD, edgecolor="#3a2820", label="wardrobe"),
               Patch(facecolor=C_DARK, edgecolor="#111111", label="TV / bracket"),
               Patch(facecolor="#cfe3ef", edgecolor=C_AIR, label="fan"),
               Patch(facecolor=C_AIR, edgecolor=C_AIR, label="air path")]
    ax.legend(handles=handles, loc="upper left", bbox_to_anchor=(-0.02, -0.055),
              ncol=5, frameon=False, fontsize=5.9, handlelength=1.1,
              columnspacing=1.0, handletextpad=0.4, borderpad=0.0)


def figure(path):
    fig = plt.figure(figsize=(5.75, 4.55), dpi=200)
    ax = fig.add_axes([0.02, 0.075, 0.96, 0.80])
    return fig, ax


def save(fig, path):
    fig.savefig(path, facecolor="white")
    plt.close(fig)


# --------------------------------------------------------------------------- #
# the layouts
# --------------------------------------------------------------------------- #
# furniture rectangles: (x, y, w, h) in inches
EXISTING = dict(bed=(84, 48, BED, BED), ward=(0, 18, WARD[1], WARD[0]), tv=(152, 6, 16, 36),
                fan=(120, 36))

OPT1 = dict(bed=(84, 48, BED, BED), ward=(0, 18, WARD[1], WARD[0]), tv=None,
            fan=(44, 36))

OPT2 = dict(bed=(96, 48, BED, BED), ward=(0, 18, WARD[1], WARD[0]), tv=None,
            fan=(34, 92))

OPT3 = dict(bed=(0, 44, BED, BED), ward=(4, 0, WARD[0], WARD[1]), tv=None, fan=(96, 104))

KEYS = {
    "existing": [
        (1, "the bed head is against the window wall, so the full-length curtain is drawn "
            "down to the pillows and the 54 in window has not been opened",
         92, 104, C_WARN),
        (2, "the AC hangs on the same wall immediately west of the headboard, so its throw "
            "lands on the pillow rather than the room", 62, 106, C_WARN),
        (3, "the wardrobe takes 84 in of the 120 in west wall, which is what keeps the bed "
            "pinned under the window", 11, 90, C_WARN),
        (4, "the TV stand stands inside the door swing: the door cannot open fully and you "
            "squeeze past it every time you come in", 160, 24, C_WARN),
        (5, "the fan lives in the only clear floor you have, on the walking line between the "
            "door and the bed", 120, 36, C_WARN),
    ],
    "opt1": [
        (1, "the bed does not move — this option fixes what surrounds it", 88, 72, C_AIR),
        (2, "the TV stand leaves the door swing and goes on the free stretch of the south wall, "
            "west of the bathroom door, on a swivel bracket", 8, 10, C_AIR),
        (3, "the full-length curtain is replaced by a blind that stops above the headboard — the "
            "headboard is 40 in and the sill is 36 in, so the lower sash is still blocked", 100, 110, C_AIR),
        (4, "an AC deflector sends the cold air along the ceiling instead of down onto the head "
            "of the bed", 34, 113, C_AIR),
        (5, "the fan moves off the walking line into the south-west corner and aims up at the "
            "window", 44, 36, C_AIR),
    ],
    "opt2": [
        (1, "the bed turns 90° into the north-east corner: its head goes to the east wall and "
            "the 40 in headboard finally leaves the window", 112, 62, C_AIR),
        (2, "only the bed's 20 in side now runs under the sill — the sash clears it and a blind "
            "drops behind the bed, so the window opens properly", 88, 110, C_AIR),
        (3, "the corridor between the wardrobe and the bed widens from 62 in to 74 in, and the "
            "floor in the middle is one piece", 60, 58, C_AIR),
        (4, "the TV keeps a wall, but not a straight one: the south wall, on a swivel bracket, "
            "watched at an angle — this is the price of the turn", 34, 10, C_AIR),
        (5, "the fan stands in the north-west corner, off the walking line, pushing the "
            "window's air across the bed", 34, 92, C_AIR),
    ],
    "opt3": [
        (1, "the wardrobe leaves the west wall and stands on the south wall, west of the "
            "bathroom door", 72, 5, C_AIR),
        (2, "the bed head goes to the west wall: the whole 54 in window is now in front of open "
            "floor", 16, 104, C_AIR),
        (3, "the TV goes on the east wall bracket, straight in front of the bed", 150, 28, C_AIR),
        (4, "the fan sits under the window and drives air the length of the room to the open "
            "door", 96, 104, C_AIR),
        (5, "22 in is left in front of the wardrobe doors — enough for one door at a time, and "
            "the reason this option starts by emptying the wardrobe", 60, 33, C_WARN),
    ],
}


def plan_existing(path):
    fig, ax = figure(path)
    shell(ax, "EXISTING — one bed, one window, and neither of them working",
          "Bed 72 × 72 in under the window · wardrobe 84 in on the west wall · TV in the door swing")
    d = EXISTING
    wardrobe(ax, *d["ward"])
    bed(ax, *d["bed"], head="north")
    tv(ax, *d["tv"])
    fan(ax, *d["fan"], r=9, label="")
    flow(ax, [(120 * IN, 48 * IN), (118 * IN, 96 * IN), (112 * IN, 108 * IN)])
    flow_label(ax, 122, 62, "air stops\nat the bed")
    pins(ax, KEYS["existing"])
    legend(ax)
    save(fig, path)


def plan_opt1(path):
    fig, ax = figure(path)
    shell(ax, "OPTION 1 — ‘Reset’  ·  nothing moved, everything freed",
          "No furniture leaves its wall · ₦0–35k · one afternoon · the door opens and the blind replaces the curtain")
    d = OPT1
    wardrobe(ax, *d["ward"])
    bed(ax, *d["bed"], head="north")
    tv_bracket(ax, "south", 16, 52, "TV on swivel bracket")
    fan(ax, *d["fan"], r=9, label="")
    flow(ax, [(48 * IN, 44 * IN), (72 * IN, 76 * IN), (96 * IN, 104 * IN), (110 * IN, 112 * IN)])
    flow_label(ax, 50, 50, "fan pushes\nair toward\nthe window")
    pins(ax, KEYS["opt1"])
    legend(ax)
    save(fig, path)


def plan_opt2(path):
    fig, ax = figure(path)
    shell(ax, "OPTION 2 — ‘Turn the bed’  ·  the wardrobe stays put",
          "Bed rotates 90° into the north-east corner · ₦15–60k · one day · the corridor widens 62 → 74 in")
    d = OPT2
    wardrobe(ax, *d["ward"])
    bed(ax, *d["bed"], head="east")
    tv_bracket(ax, "south", 40, 76, "TV on swivel bracket")
    fan(ax, *d["fan"], r=9, label="")
    flow(ax, [(44 * IN, 94 * IN), (66 * IN, 90 * IN), (92 * IN, 84 * IN)])
    pins(ax, KEYS["opt2"])
    legend(ax)
    save(fig, path)


def plan_opt3(path):
    fig, ax = figure(path)
    shell(ax, "OPTION 3 — ‘Free the room’  ·  the wardrobe is what is jamming it",
          "Wardrobe to the south wall, bed to the west wall · ₦60–150k · 1–2 days · window 100% clear")
    d = OPT3
    wardrobe(ax, *d["ward"])
    bed(ax, *d["bed"], head="west")
    tv_bracket(ax, "east", 52, 88, "TV on bracket")
    fan(ax, *d["fan"], r=9, label="")
    flow(ax, [(110 * IN, 112 * IN), (112 * IN, 60 * IN), (118 * IN, 24 * IN)])
    flow_label(ax, 114, 76, "window → room\n→ open door")
    pins(ax, KEYS["opt3"])
    legend(ax)
    save(fig, path)


# --------------------------------------------------------------------------- #
# measures used in the report
# --------------------------------------------------------------------------- #
def rects_overlap(a, b):
    ax0, ay0, aw, ah = a
    bx0, by0, bw, bh = b
    return not (ax0 + aw <= bx0 or bx0 + bw <= ax0 or ay0 + ah <= by0 or by0 + bh <= ay0)


def measure(d, step=2.0):
    obstacles = [d["bed"], d["ward"]]
    if d.get("tv"):
        obstacles.append(d["tv"])

    # the fan is deliberately left out: it is 18 in across and you move it with a foot
    foot = sum(o[2] * o[3] for o in obstacles) * IN * IN
    clear = (W * H) * IN * IN - foot

    # largest uninterrupted axis-aligned rectangle of floor
    nx, ny = int(W / step), int(H / step)
    grid = [[True] * ny for _ in range(nx)]
    for i in range(nx):
        for j in range(ny):
            cx, cy = i * step + step / 2, j * step + step / 2
            for o in obstacles:
                if o[0] <= cx <= o[0] + o[2] and o[1] <= cy <= o[1] + o[3]:
                    grid[i][j] = False
                    break
    best = (0, 0, 0)
    heights = [0] * nx
    for j in range(ny):
        for i in range(nx):
            heights[i] = heights[i] + 1 if grid[i][j] else 0
        stack = []
        for i in range(nx + 1):
            h = heights[i] if i < nx else 0
            start = i
            while stack and stack[-1][1] >= h:
                s, hh = stack.pop()
                area = hh * (i - s)
                if area > best[0]:
                    best = (area, hh * step, (i - s) * step)
                start = s
            stack.append((start, h))
    _, bh, bw = best

    # does the bed break the plane of the window, and is the AC over it?
    bx, by, bwidth, bheight = d["bed"]
    under_window = rects_overlap((bx, by, bwidth, bheight), (WIN[0], H - 1, WIN[1] - WIN[0], 1))
    under_ac = rects_overlap((bx, by, bwidth, bheight), (AC[0], H - 1, AC[1] - AC[0], 1))
    swing = (DOOR[0], 0, DOOR[1] - DOOR[0], DOOR[1] - DOOR[0])
    in_swing = any(rects_overlap(o, swing) for o in obstacles)

    return dict(clear=clear, big_w=bw * IN, big_h=bh * IN,
                big_area=bw * bh * IN * IN, foot=foot,
                under_window=under_window, under_ac=under_ac, in_swing=in_swing)


if __name__ == "__main__":
    out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "deliverables", "04_plans")
    os.makedirs(out, exist_ok=True)
    plan_existing(os.path.join(out, "plan_0_existing.png"))
    plan_opt1(os.path.join(out, "plan_1_reset.png"))
    plan_opt2(os.path.join(out, "plan_2_turn_bed.png"))
    plan_opt3(os.path.join(out, "plan_3_free_room.png"))
    for name in ("plan_0_existing", "plan_1_reset", "plan_2_turn_bed", "plan_3_free_room"):
        old = os.path.join(out, {"plan_1_reset": "plan_1_clear_aisle.png",
                                 "plan_2_turn_bed": "plan_2_one_bed.png",
                                 "plan_3_free_room": "plan_3_l_shape.png"}.get(name, name))
        if old != os.path.join(out, name) and os.path.exists(old):
            os.remove(old)
    print("plans written to", out)
    for label, d in (("existing", EXISTING), ("option 1", OPT1),
                     ("option 2", OPT2), ("option 3", OPT3)):
        m = measure(d)
        print(f"{label:9s} clear {m['clear']:5.2f} m²  furniture {m['foot']:4.2f} m²  "
              f"largest rect {m['big_w']:4.2f} x {m['big_h']:4.2f} m = {m['big_area']:4.2f} m²  "
              f"bed under window {m['under_window']}  under AC {m['under_ac']}  "
              f"furniture in swing {m['in_swing']}")
