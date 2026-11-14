"""Builds deliverable 04 - the bedroom rearrangement study (three options for
more space and better airflow) from the reviewed video plus the drawn plans."""
import os
import subprocess

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import room_plans

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PLANS = os.path.join(ROOT, "deliverables", "04_plans")
OUT = os.path.join(ROOT, "deliverables", "04_Room_Rearrangement_Options_Jemai.docx")
FRAMES = "/home/user/work/frames"

NAVY = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)


def h1(doc, text):
    p = doc.add_heading(level=1)
    r = p.add_run(text)
    r.font.size = Pt(14)
    r.font.color.rgb = NAVY
    return p


def h2(doc, text):
    p = doc.add_heading(level=2)
    r = p.add_run(text)
    r.font.size = Pt(11.5)
    r.font.color.rgb = NAVY
    return p


def para(doc, text, size=9.5, italic=False, colour=None, space_after=4, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.italic = italic
    r.bold = bold
    if colour is not None:
        r.font.color.rgb = colour
    return p


def bullets(doc, items, size=9.5):
    for it in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(1.5)
        if isinstance(it, tuple):
            r = p.add_run(it[0] + " ")
            r.bold = True
            r.font.size = Pt(size)
            r2 = p.add_run(it[1])
            r2.font.size = Pt(size)
        else:
            r = p.add_run(it)
            r.font.size = Pt(size)


def shade(cell, hex_colour):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_colour)
    tcPr.append(shd)


def table(doc, head, rows, widths, fontsize=8.5, zebra=True):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    hdr = t.rows[0]
    tr = hdr._tr.get_or_add_trPr()
    tr.append(OxmlElement("w:tblHeader"))
    for i, h in enumerate(head):
        c = hdr.cells[i]
        c.width = Cm(widths[i])
        c.text = ""
        p = c.paragraphs[0]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(fontsize)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        shade(c, "1F3864")
    for j, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            c = cells[i]
            c.width = Cm(widths[i])
            c.text = ""
            p = c.paragraphs[0]
            r = p.add_run(str(v))
            r.font.size = Pt(fontsize)
            if i == 0:
                r.bold = True
            if zebra and j % 2 == 1:
                shade(c, "F2F5F9")
    return t


def keylist(doc, items, size=9.0):
    """The numbered pins on the plan, spelled out as normal document text."""
    for n, text, *_ in items:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.left_indent = Cm(0.5)
        r = p.add_run(f"{n}   ")
        r.bold = True
        r.font.size = Pt(size)
        r.font.color.rgb = NAVY
        r2 = p.add_run(text)
        r2.font.size = Pt(size)


def figure(doc, path, caption, width=15.4):
    doc.add_picture(path, width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    para(doc, caption, size=8, italic=True, colour=GREY, space_after=8)


def build():
    subprocess.run(["python3", os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                            "room_plans.py")], check=True)
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(9.5)
    for s in doc.sections:
        s.top_margin = Cm(2.0)
        s.bottom_margin = Cm(1.8)
        s.left_margin = Cm(2.2)
        s.right_margin = Cm(2.0)

    # ---------------------------------------------------------------- title
    p = doc.add_paragraph()
    r = p.add_run("BEDROOM REARRANGEMENT STUDY")
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = NAVY
    p = doc.add_paragraph()
    r = p.add_run("Three options for more usable space and better airflow")
    r.font.size = Pt(13)
    r.font.color.rgb = GREY
    para(doc, "JEMAI INTERNATIONAL LIMITED  ·  staff accommodation, Ogba Ijaiye, Lagos  ·  "
              "prepared November 2026", size=9, colour=GREY, space_after=10)
    para(doc, "Source: the 39-second room video supplied as 'Room video.mp4' (392 × 848, 1,179 "
              "frames). Every option below keeps the existing furniture unless it says otherwise: "
              "no structural work, no new electrical points, no new plumbing.", size=9, italic=True)
    para(doc, "Dimensions are not stated in the video, so the plans assume a 3.40 m × 3.30 m room "
              "(11.2 m²) — the size that fits two 90 cm beds, a 0.60 m wardrobe and a 0.90 m door "
              "swing the way the video shows them. Section 6 lists the three measurements to take "
              "before anything is bought or drilled.", size=9, italic=True, space_after=10)

    # ---------------------------------------------------------------- 1 survey
    h1(doc, "1. What the video shows")
    para(doc, "The camera pans once around the room. Six observations drive everything that "
              "follows, and one of them matters more than the other five.")
    figure(doc, os.path.join(FRAMES, "stills_existing.png"),
           "Stills from the video. Left (0:05): the full-length curtain comes down behind the "
           "headboard and rests on the pillows, so the window cannot be opened. "
           "Right (0:11): the open shelving column, full to the top, beside the closed wardrobe.",
           width=13.0)
    table(doc,
          ["Element", "As filmed", "Why it matters"],
          [["Beds", "Two 90 cm single beds pushed together, heads on the window wall, feet into the "
                    "room, roughly centred", "1.8 m of a 3.40 m wall is occupied in the middle, "
                                           "leaving two 0.55 m slots that are too narrow to use"],
           ["Window W1", "1.60 m window behind the bed heads, covered by a full-length curtain that "
                         "touches the bedding", "The room's largest opening is out of service — the "
                                                 "curtain is effectively a wall"],
           ["Window W2", "A second, smaller window on the side wall, close to the stacked boxes",
            "Blocked by storage; with W1 also shut, the room has no cross-ventilation"],
           ["Wardrobe", "1.8 m run: a 1.20 m closed wardrobe plus a 0.60 m open shelving column",
            "The open shelves are the only storage, so they overflow — which is why clothes end up "
            "hung on door fronts"],
           ["TV + dresser", "TV standing on a 1.10 m chest of drawers, parked beside the entrance "
                            "door, cluttered with remotes and boxes",
            "It sits inside the 0.90 m door swing: the first thing you meet entering, and the reason "
            "the walkway pinches"],
           ["Air conditioning", "Two split indoor units — one above the window, one above the "
                                "wardrobe — both discharging onto furniture",
            "Cold air lands on the pillows and on the wardrobe face instead of the open floor; the "
            "thermostat reads wrong and the room runs hot"],
           ["Fan + boxes", "Standing fan in a corner, boxed in by stacked plastic storage crates",
            "The only moving-air device is where the air is already stagnant"]],
          [2.6, 5.6, 7.2], fontsize=8.2)

    # ---------------------------------------------------------------- 2 problems
    h1(doc, "2. The five things that are actually wrong")
    para(doc, "None of them is about floor area. A 11.2 m² room with a 1.8 m bed pair and a 1.8 m "
              "wardrobe is not a small room — it is a room whose air and storage are in the wrong "
              "places. That is why the three options are mostly about what to move and what to stop "
              "storing, not about buying a smaller bed.")
    bullets(doc, [
        ("P1 — the best window is bricked up with a curtain.",
         "Airflow in a bedroom is decided by which openings are usable, not by the fan. With W1 "
         "shut the room's only extract is a doorway."),
        ("P2 — the entrance is half-blocked.",
         "The dresser stands inside the door swing, so the door cannot be opened flat and the "
         "walking width at the threshold drops to about 0.5 m."),
        ("P3 — the beds sit in the middle of the long wall.",
         "That produces two 0.55 m slots instead of one usable 1.0–1.1 m circulation band. Slots "
         "under 0.6 m are not circulation, they are places things fall into."),
        ("P4 — storage has no home, so it lives on the doors.",
         "A 0.60 m open shelf column cannot hold the clothes of two beds; the overflow is hung on "
         "door fronts, which blocks the doors, the mirror and the en-suite."),
        ("P5 — the cooling is placed against itself.",
         "An A/C discharging onto a pillow, a fan behind crates and a blocked window all say the "
         "same thing: the air has no path. Fix the path and both machines work less."),
    ])

    # ---------------------------------------------------------------- 3 rules
    h1(doc, "3. Six rules applied to every option")
    table(doc, ["Rule", "Number used here", "Why"],
          [["Keep one opening fully clear", "W1 (1.60 m) in every option",
            "One openable window plus the door is enough to change the air in an 11 m² room in "
            "under ten minutes"],
           ["Circulation width", "0.90 m main aisle, 0.75 m minimum at the wardrobe",
            "Below 0.60 m people stop walking and start climbing over"],
           ["Nothing inside a door swing", "0.90 m radius from the entrance hinge",
            "The swing is part of the floor area — furniture in it is furniture you cannot use"],
           ["Give the air a line, in low and out high", "W2 in, W1 out, fan on the same line",
            "Cross-ventilation needs a pressure difference between two openings, not a fan pointed "
            "at a wall"],
           ["Clear space in front of an indoor unit", "0.45–0.55 m free throw",
            "A split unit that hits a bed or a wardrobe short-circuits and ices up"],
           ["Every object gets a declared home", "wardrobe + bed boxes + one bench",
            "Storage that is 'somewhere' becomes storage on doors"]],
          [3.4, 4.0, 8.0], fontsize=8.2)

    # ---------------------------------------------------------------- 4 options
    h1(doc, "4. Three options")

    h2(doc, "Option 1 — ‘Clear the aisle’  ·  space and airflow for almost no spend")
    figure(doc, os.path.join(PLANS, "plan_1_clear_aisle.png"),
           "Option 1: both beds stay; they move 0.55 m west, the dresser leaves the door swing and "
           "the fan takes the south-east corner.", width=11.6)
    keylist(doc, room_plans.KEYS["opt1"])
    para(doc, "In a sentence: keep everything, move four things, and the room gains a 0.90 m aisle, "
              "a usable door and a working air path.", size=9.5, bold=True)
    bullets(doc, [
        ("Move", "the bed pair 0.55 m west, tight into the west wall, heads still at the window wall."),
        ("Move", "the TV dresser from beside the door to the south-west corner — the TV ends up "
                 "diagonal to the beds, which is fine at this size."),
        ("Change", "the full-length curtain for a short curtain or a roller blind that stops at the "
                   "headboard height, so the east half of W1 can be opened."),
        ("Move", "the fan from behind the boxes to the south-east corner, aimed north up the aisle "
                 "towards W1; put the boxes inside the wardrobe or under the beds."),
        ("Add", "a hook rail on the back of the en-suite door and two hooks inside the wardrobe "
                "door — the clothes on the doors get a home."),
    ])
    table(doc, ["", "Result"],
          [["Space", "0.90 m × 3.30 m clear aisle on the wardrobe side (+2.9 m² of usable floor), "
                     "entrance threshold clear, door opens flat"],
           ["Airflow", "W1's east half opens; W2 is reachable once the boxes move; the fan now has a "
                       "3.2 m straight run to push air out of W1. The A/C over the window no longer "
                       "blows onto a pillow"],
           ["Cost", "₦0–25,000 (hook rail, short curtain or blind, storage boxes)"],
           ["Effort", "One afternoon, two people, no tools beyond a drill"],
           ["Trade-off", "The west half of W1 still sits behind the beds, and the beds still occupy "
                         "the middle of the long wall"]],
          [2.2, 13.2], fontsize=8.4)

    h2(doc, "Option 2 — ‘One bed, real space’  ·  floor-space first")
    figure(doc, os.path.join(PLANS, "plan_2_one_bed.png"),
           "Option 2: one bed against the south wall, both windows clear, dresser gone, TV on a "
           "bracket, 1.9 m² of open floor.", width=11.6)
    keylist(doc, room_plans.KEYS["opt2"])
    para(doc, "In a sentence: if only one person sleeps here, removing the second bed is worth more "
              "than every other change on this page combined.", size=9.5, bold=True)
    bullets(doc, [
        ("Remove", "bed 2 (or replace both singles with one 1.20 m double on the same wall — that "
                   "still frees 1.1 m² and keeps two sleepers)."),
        ("Place", "the remaining bed with its head on the south wall, east of the en-suite door, so "
                  "it fouls neither door nor window."),
        ("Remove", "the dresser entirely; wall-bracket the TV on the short wall beside W1, and move "
                   "its contents into the wardrobe and a low 0.40 m bench."),
        ("Keep", "the wardrobe where it is, with a 0.95 m aisle in front of it."),
    ])
    table(doc, ["", "Result"],
          [["Space", "1.9 m² of open floor plus a 0.5 m² strip where the dresser was; the room "
                     "reads roughly twice its current size from the door"],
           ["Airflow", "W1 fully openable and W2 clear: genuine cross-ventilation, and the two A/C "
                       "units finally discharge into open floor. The fan becomes optional"],
           ["Cost", "₦0 if bed 2 simply comes out; ₦150,000–400,000 if a 1.20 m bed, bench and "
                    "bracket are bought (indicative Lagos prices, to be quoted)"],
           ["Effort", "One day, including disposing of the second bed"],
           ["Trade-off", "It only works if the second bed is genuinely spare. If guests use it, "
                         "Option 3 keeps both beds and gets most of the airflow benefit"]],
          [2.2, 13.2], fontsize=8.4)

    h2(doc, "Option 3 — ‘L-shape, big window free’  ·  airflow first, both beds stay")
    figure(doc, os.path.join(PLANS, "plan_3_l_shape.png"),
           "Option 3: the beds turn into an L along the west and south walls, freeing the whole "
           "1.60 m window and a 0.95 m aisle.", width=11.6)
    keylist(doc, room_plans.KEYS["opt3"])
    para(doc, "In a sentence: if both beds must stay, put them end-to-end instead of side-by-side — "
              "the same floor area, but the window stops being behind a headboard.", size=9.5,
         bold=True)
    bullets(doc, [
        ("Turn", "the beds into an L: bed 1 with its head on the south wall east of the en-suite "
                 "door, bed 2 with its head at the window wall in the west corner."),
        ("Free", "the 1.60 m window: it now opens over open floor, and the A/C above it discharges "
                 "into the room instead of onto a pillow."),
        ("Remove", "the dresser; bracket the TV in the north-east corner and keep the aisle clear."),
        ("Keep", "the fan at the south end of the aisle, aimed north — a 3.4 m straight run to the "
                 "open window."),
        ("Accept", "W2 ends up behind bed 2. Fit a short blind there rather than a full curtain, and "
                   "treat W1 as the working opening."),
    ])
    table(doc, ["", "Result"],
          [["Space", "0.95 m × 2.7 m aisle plus a 0.90 m × 1.25 m free bay under the window "
                     "(≈3.7 m² of clear floor), with both beds retained"],
           ["Airflow", "Best of the three with two beds: the largest window is fully open, the "
                       "fan has an unobstructed run, and both A/C units throw into open floor"],
           ["Cost", "₦15,000–60,000 (bracket, short blind for W2, hook rail)"],
           ["Effort", "Two to three hours with two people — the beds only need to be turned, not "
                      "dismantled"],
           ["Trade-off", "The two beds no longer sit side by side, and one window stays partly "
                         "screened. The TV serves bed 1 straight on and bed 2 at an angle"]],
          [2.2, 13.2], fontsize=8.4)

    # ---------------------------------------------------------------- 5 comparison
    h1(doc, "5. Which one")
    table(doc,
          ["", "Option 1\nClear the aisle", "Option 2\nOne bed", "Option 3\nL-shape"],
          [["Usable floor gained", "+2.9 m² aisle", "+2.4 m²", "+3.7 m²"],
           ["Window W1 usable", "East half", "Fully", "Fully"],
           ["Window W2 usable", "Yes (boxes moved)", "Yes", "Partly — behind bed 2"],
           ["Beds kept", "2", "1 (or one 1.20 m double)", "2"],
           ["Cost band", "₦0–25k", "₦0–400k", "₦15–60k"],
           ["Effort", "1 afternoon", "1 day", "2–3 hours"],
           ["Reversible", "Yes, trivially", "Yes, but a bed has to come back", "Yes"],
           ],
          [3.4, 4.0, 4.0, 4.0], fontsize=8.4)
    para(doc, "Recommendation.", bold=True, size=9.8, space_after=2)
    bullets(doc, [
        "If both beds stay — do Option 3. It costs about the price of a wall bracket and a blind, "
        "takes an afternoon, and it is the only arrangement in which the big window actually works.",
        "If the second bed is spare — do Option 2. Nothing else you can do to this room returns as "
        "much floor per naira.",
        "If this weekend is the only window you have — do Option 1. It needs no purchases and it "
        "removes the two things you notice every single day: the blocked door and the fan blowing "
        "into a corner.",
    ])
    para(doc, "Whichever you choose, do these three things regardless: get the dresser out of the "
              "door swing, stop the curtain touching the bed, and give the clothes on the doors a "
              "hook or a rail behind a door. They cost almost nothing and they fix the three "
              "problems you feel every day.", size=9.5, italic=True)

    # ---------------------------------------------------------------- 6 measure
    h1(doc, "6. Before you move anything")
    bullets(doc, [
        ("Measure three things.", "Wall-to-wall in both directions (ignore the wardrobe), the width "
                                  "of the entrance door and the direction it swings, and the sill "
                                  "height and width of both windows. If the room is more than about "
                                  "0.2 m different from 3.40 × 3.30 m, tell me and I will re-draw."),
        ("Check what the wardrobe actually is.", "If the 1.8 m run is two separate units, the open "
                                                 "shelving column can often be swapped to the other "
                                                 "end of the run — which alone frees the corner."),
        ("Confirm the second bed's future.", "Options 2 and 3 diverge on this single question."),
        ("Check the curtain rail.", "If the rail is fixed above the window, a short curtain or blind "
                                    "is a five-minute change; if it is a ceiling track, a blind is "
                                    "the cheaper answer."),
    ])
    para(doc, "A 90-minute sequence that works for any of the three:", bold=True, size=9.5,
         space_after=2)
    table(doc, ["Step", "Action", "Minutes"],
          [["1", "Empty the dresser into the wardrobe and boxes; take the dresser out of the room "
                "entirely (it can come back in Option 1, in the corner)", "20"],
           ["2", "Move the boxes out of the corners; put what is seasonal under the beds", "15"],
           ["3", "Move the beds to the position in the chosen option — two people, on the floor, no "
                 "dismantling", "20"],
           ["4", "Set the fan and A/C as drawn, then stand at the door and check the sight line to "
                 "the window", "5"],
           ["5", "Fit the curtain/blind change and the hook rails", "30"]],
          [1.4, 12.4, 1.8], fontsize=8.4)

    # ---------------------------------------------------------------- 7 shopping
    h1(doc, "7. Shopping list (indicative, Lagos, November 2026)")
    para(doc, "Prices are a planning guide only — request quotes before committing. Every item is "
              "optional except the hook rail, which is what stops the clothes going back on the "
              "doors.", size=8.8, italic=True)
    table(doc, ["Item", "Used in", "Indicative ₦"],
          [["TV wall bracket (up to 43\") + 4 anchors", "Options 2 and 3", "15,000 – 35,000"],
           ["Hook rail (0.6 m) + 6 adhesive/through-door hooks", "All three", "8,000 – 15,000"],
           ["Flat under-bed storage boxes (pack of 3)", "All three", "12,000 – 25,000"],
           ["Short curtain (sill/headboard length) or roller blind 1.6 m", "Options 1 and 3",
            "25,000 – 65,000"],
           ["Blind for W2, 1.2 m", "Option 3", "18,000 – 40,000"],
           ["Low bench / storage bench, 0.40 m deep", "Option 2", "40,000 – 80,000"],
           ["1.20 m bed frame + mattress (only if both singles are replaced)", "Option 2",
            "180,000 – 400,000"]],
          [8.2, 3.4, 3.8], fontsize=8.4)

    # ---------------------------------------------------------------- appendix
    doc.add_page_break()
    h1(doc, "Appendix A — the existing arrangement, drawn")
    figure(doc, os.path.join(PLANS, "plan_0_existing.png"),
           "Numbered pins match the five problems in section 2. Dimensions assumed; the layout "
           "relationships are as filmed.", width=12.4)
    keylist(doc, room_plans.KEYS["existing"])
    h1(doc, "Appendix B — how this was prepared")
    bullets(doc, [
        ("Source reviewed.", "'Room video.mp4' supplied on 14 November 2026 — 39.5 seconds, "
                             "392 × 848 px, 1,179 frames. Fifteen frames were sampled across the "
                             "pan and the room was reconstructed from them."),
        ("What the video cannot show.", "Dimensions, ceiling height, which walls are external, and "
                                        "whether the second window actually opens. All three "
                                        "options are therefore drawn to an assumed 3.40 × 3.30 m "
                                        "plan and are directionally — not dimensionally — correct."),
        ("Files.", "'deliverables/04_plans/plan_0_existing.png' and plan_1 to plan_3 are the "
                   "drawings; 'build/room_plans.py' regenerates them, so any measurement you send "
                   "back is a one-line change."),
        ("Not in scope.", "Electrical, plumbing, structural and safety work; furniture procurement; "
                          "and anything that needs a landlord's consent."),
    ])

    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print("wrote", build())
