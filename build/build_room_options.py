"""Builds deliverable 04 - the bedroom rearrangement study.

Room as measured by the occupant: 168 x 120 in (14 x 10 ft), one 72 x 72 in bed,
one 84 x 22 in wardrobe, one window, one AC, one TV stand, one bathroom door,
entrance door opening into the room.
"""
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
    ncols = len(widths)
    t = doc.add_table(rows=0 if head is None else 1, cols=ncols)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    if head is not None:
        hdr = t.rows[0]
        tr = hdr._tr.get_or_add_trPr()
        tr.append(OxmlElement("w:tblHeader"))
        for i, h in enumerate(head):
            c = hdr.cells[i]
            c.width = Cm(widths[i])
            c.text = ""
            r = c.paragraphs[0].add_run(h)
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
            r = c.paragraphs[0].add_run(str(v))
            r.font.size = Pt(fontsize)
            if i == 0:
                r.bold = True
            if zebra and j % 2 == 1:
                shade(c, "F2F5F9")
    return t


def keylist(doc, items, size=8.8):
    """The numbered pins on the plan, spelled out as normal document text."""
    for n, text, *_ in items:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1.0)
        p.paragraph_format.left_indent = Cm(0.5)
        r = p.add_run(f"{n}   ")
        r.bold = True
        r.font.size = Pt(size)
        r.font.color.rgb = NAVY
        r2 = p.add_run(text)
        r2.font.size = Pt(size)


def keytitle(doc, text="Key to the numbers on the plan"):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1.5)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(7.6)
    r.font.color.rgb = GREY
    return p


def page_footer(doc):
    p = doc.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Jemai International Limited  ·  bedroom rearrangement study  ·  page ")
    r.font.size = Pt(7.5)
    r.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "15")
    rpr.append(sz)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = "1"
    run.append(t)
    fld.append(run)
    p._p.append(fld)


def figure(doc, path, caption, width=13.2):
    doc.add_picture(path, width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    para(doc, caption, size=7.8, italic=True, colour=GREY, space_after=6)


def build():
    subprocess.run(["python3", os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                            "room_plans.py")], check=True)
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(9.5)
    for s in doc.sections:
        s.top_margin = Cm(1.9)
        s.bottom_margin = Cm(1.7)
        s.left_margin = Cm(2.1)
        s.right_margin = Cm(1.9)

    # -------------------------------------------------------------- title
    p = doc.add_paragraph()
    r = p.add_run("BEDROOM REARRANGEMENT STUDY")
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = NAVY
    p = doc.add_paragraph()
    r = p.add_run("One bed, one window, three ways to get the room back")
    r.font.size = Pt(13)
    r.font.color.rgb = GREY
    para(doc, "JEMAI INTERNATIONAL LIMITED  ·  staff accommodation, Ogba Ijaiye, Lagos  ·  "
              "prepared November 2026", size=9, colour=GREY, space_after=8)
    para(doc, "Room: 168 × 120 in (14 ft × 10 ft) — 13.0 m². Bed 72 × 72 in. Wardrobe 84 × 22 in, "
              "90 in high. One window, one air conditioner, one TV stand, one bathroom door, and "
              "an entrance door that opens into the room. Every option keeps the existing "
              "furniture: no structural work, no new wiring, no new plumbing.", size=9, italic=True,
         space_after=10)

    # -------------------------------------------------------------- 1
    h1(doc, "1. The room you have")
    para(doc, "This room is not small. At 13.0 m² with a 6 × 6 ft bed and a 7 ft wardrobe it has "
              "8.1 m² of floor left over — nearly two-thirds of the room. The reason it feels "
              "tight is where that floor is, not how much of it there is.")
    figure(doc, os.path.join(PLANS, "stills_existing.png"),
           "Left (0:05): the AC sits on the window wall, the full-length curtain is drawn down "
           "behind the headboard and rests on the pillows. Right (0:10): the open shelving column "
           "of the wardrobe, full to the top, with a towel and a jacket hung on the door.",
           width=12.6)
    table(doc,
          ["Element", "Size", "Where it is", "What it costs the room"],
          [["Room", "168 × 120 in\n4.27 × 3.05 m", "—", "13.0 m² of floor; 8.1 m² of it clear"],
           ["Bed", "72 × 72 in\n1.83 × 1.83 m", "Head against the window wall, roughly centred on it",
            "3.34 m², and the headboard stands in front of the only window"],
           ["Wardrobe", "84 × 22 in, 90 in high\n2.13 × 0.56 m", "West wall, 18 in from the south "
            "corner", "1.19 m², and 70% of the west wall — see §2, P3"],
           ["TV stand", "36 × 16 in\n0.91 × 0.41 m", "East wall, in the door swing",
            "0.37 m², and the door cannot open flat"],
           ["Window", "54 in wide\n1.37 m", "Window wall, ahead as you come in",
            "The room's only opening — and the only way air leaves"],
           ["AC", "32 in wide, high on the wall", "Window wall, just west of the window",
            "Discharges onto the bed's head end"],
           ["Doors", "Entrance 32 in, bathroom 32 in", "Both on the wall you enter through",
            "The entrance swing takes 0.66 m² out of the south-east corner"]],
          [2.2, 4.0, 4.4, 5.9], fontsize=8.0)

    # -------------------------------------------------------------- 2
    h1(doc, "2. What is actually wrong")
    para(doc, "Six things, in order of how much they cost you. Only the third one is a layout "
              "problem in the usual sense; the rest are things that can be fixed without moving a "
              "single piece of furniture.")

    para(doc, "P1  The headboard is in front of the window.", bold=True, space_after=1)
    para(doc, "The sill is about 36 in above the floor and the headboard is about 40 in, so the "
              "lower sash is behind it. Add a full-length curtain drawn down to the pillows and the "
              "window has not been opened. That matters more than it sounds, because it is the "
              "room's only window — see P6.")

    para(doc, "P2  The AC points at the pillow.", bold=True, space_after=1)
    para(doc, "The unit is on the same wall as the bed's head, immediately west of the "
              "headboard, and the louvres throw down and out. The cold air lands on the person, the thermostat senses "
              "a cold room long before the room is cold, and the wall behind the bed collects the "
              "condensate.")

    para(doc, "P3  The wardrobe is what pins the bed under the window.", bold=True, space_after=1)
    para(doc, "This is the one that matters. The wardrobe takes 84 in of the 120 in west wall, so "
              "nothing else can stand on that wall: 84 + 72 is more than 120. The south wall is "
              "taken by the bathroom door and the entrance door. The window and the AC take the "
              "window wall. The east wall is the door swing. There is therefore nowhere for a "
              "6 ft bed to go except under the window — which is why it has always been there, and "
              "why every rearrangement that leaves the wardrobe alone only moves the problem.")

    para(doc, "P4  The TV stand is inside the door swing.", bold=True, space_after=1)
    para(doc, "A 32 in door needs a 32 × 32 in clear quadrant. The stand stands in it, so the leaf "
              "stops against the stand instead of the wall and the corner behind it is dead "
              "space you cannot reach.")

    para(doc, "P5  The only storage is open shelving.", bold=True, space_after=1)
    para(doc, "About 28 in of the 84 in run is open shelves, floor to ceiling, with no drawers and "
              "no boxes. Folded clothes do not stay in an open shelf — they overflow onto the "
              "wardrobe door, the towel rail and the floor, which is what the video shows.")

    para(doc, "P6  One window means the air has to go through the door.", bold=True, space_after=1)
    para(doc, "With a single opening, ventilation is single-sided: air comes in and leaves through "
              "the same 54 in gap, and the useful fresh-air zone only reaches about twice the "
              "window's height into the room — roughly 6 ft. Beyond that the air is stale however "
              "hard the fan blows. The two levers you actually have are (a) keeping the window "
              "clear and (b) giving the air a second exit, which is the door. A 1 in gap under the "
              "door, or leaving it ajar at night, is worth more than a bigger fan.")

    # -------------------------------------------------------------- 3
    h1(doc, "3. The rules every option follows")
    table(doc,
          ["Rule", "Why", "How it shows on the plans"],
          [["1. Nothing above the sill in front of the window", "The sill is 36 in; anything taller "
            "than that blocks the sash", "The bed's head leaves the window wall in Options 2 and 3"],
           ["2. The bed keeps one wall and one corner", "A 6 × 6 ft bed with access on four sides "
            "eats 5 m² to do the job of 3.3 m²", "Options 2 and 3 both tuck the bed into a corner"],
           ["3. The door swing stays empty", "32 × 32 in of quadrant, every time you open the door",
            "The TV leaves the south-east corner in all three options"],
           ["4. One piece of open floor, not three strips", "Three narrow strips feel smaller than "
            "one square of the same area", "Measured in §5 as the largest clear rectangle"],
           ["5. Wardrobe doors need 22 in in front", "A 22 in door needs 22 in to swing",
            "Option 3 keeps exactly 22 in, and says so"],
           ["6. Storage closes", "Open shelves plus no drawers equals clothes on the floor",
            "Boxes inside the run and a hook rail on a wall, not on the wardrobe door"]],
          [4.6, 6.0, 5.9], fontsize=8.2)

    # -------------------------------------------------------------- 4
    h1(doc, "4. The three options")

    h2(doc, "Option 1 — ‘Reset’  ·  nothing moved, everything freed")
    para(doc, "No furniture leaves its wall. You buy a blind, an AC deflector and two hook rails, "
              "and you move three things: the TV, the fan, and the things hanging on the wardrobe "
              "door.", space_after=2)
    figure(doc, os.path.join(PLANS, "plan_1_reset.png"),
           "Option 1. The bed does not move. The TV leaves the door swing for the free stretch of "
           "the south wall, the fan leaves the walking line, and a blind replaces the curtain.")
    keytitle(doc)
    keylist(doc, room_plans.KEYS["opt1"])
    table(doc,
          None,
          [["What moves", "TV stand out of the door swing (south wall, swivel bracket); fan to the "
                          "south-west corner; curtain out, blind in; hooks on the wall"],
           ["What you gain", "The door opens flat; 0.37 m² back from the TV stand; the curtain "
                             "stops touching the pillows; the cold air stops landing on the head "
                             "of the bed"],
           ["What it does not fix", "The 40 in headboard is still in front of a 36 in sill, so the "
                                    "lower sash is still blocked. The window's top pane works; the "
                                    "bottom one does not"],
           ["Spend and effort", "₦40–90k, most of it the blind · one afternoon · no help needed"]],
          [4.2, 12.2], fontsize=8.4)
    para(doc, "Worth doing even if you do nothing else: a blind on a 54 in window costs less than "
              "a decent fan, and it is the difference between a window that is sealed and a window "
              "that is half open all night.", size=9, italic=True)

    h2(doc, "Option 2 — ‘Turn the bed’  ·  the wardrobe stays put")
    para(doc, "The bed turns 90° into the north-east corner so its head goes to the east wall. The "
              "headboard leaves the window, and only the bed's 20 in side runs under the sill — the "
              "sash clears it, so the window finally opens.", space_after=2)
    figure(doc, os.path.join(PLANS, "plan_2_turn_bed.png"),
           "Option 2. The bed takes the north-east corner; the corridor between the wardrobe and "
           "the bed widens from 62 in to 74 in; the TV goes to the south wall.")
    keytitle(doc)
    keylist(doc, room_plans.KEYS["opt2"])
    table(doc,
          None,
          [["What moves", "The bed, 90°, into the north-east corner; the TV to a swivel bracket on "
                          "the south wall; the fan to the north-west corner"],
           ["What you gain", "A working window (the sash is clear of the headboard); a 74 in "
                             "corridor instead of 62 in; the largest clear rectangle goes from "
                             "4.80 m² to 5.73 m²; the AC stops pointing at the pillow"],
           ["What it costs you", "The TV loses its straight wall — it goes on the south wall and "
                                 "you watch it at an angle, or you keep it where it is and go on "
                                 "squeezing past it"],
           ["Spend and effort", "₦55–115k (blind, deflector, swivel bracket, hooks) · one day · one "
                                "helper for the mattress"]],
          [4.2, 12.2], fontsize=8.4)
    para(doc, "This is the option to take if the wardrobe cannot be emptied and moved. It is "
              "reversible in an afternoon, and it is the cheapest way to get the window back.",
         size=9, italic=True)

    h2(doc, "Option 3 — ‘Free the room’  ·  move the wardrobe, and the room opens")
    para(doc, "The wardrobe moves from the west wall to the south wall, into the 88 in between the "
              "west wall and the bathroom door — it is 84 in, so it fits with 4 in to spare. The "
              "bed's head then goes to the west wall, and 100% of the window is in front of open "
              "floor for the first time.", space_after=2)
    figure(doc, os.path.join(PLANS, "plan_3_free_room.png"),
           "Option 3. Wardrobe to the south wall, bed head to the west wall, TV on the east wall "
           "bracket straight in front of the bed, fan under the window.")
    keytitle(doc)
    keylist(doc, room_plans.KEYS["opt3"])
    table(doc,
          None,
          [["What moves", "The wardrobe, to the south wall west of the bathroom door; the bed, head "
                          "to the west wall; the TV, to an east wall bracket"],
           ["What you gain", "The whole 54 in window in front of open floor; the largest clear "
                             "rectangle goes from 4.80 m² to 6.19 m² (+29%); the bed's head is 3.4 m "
                             "from the door; the TV is dead ahead of the bed at 2.4 m"],
           ["What it costs you", "22 in in front of the wardrobe doors, so one door at a time; the "
                                 "bed's north side sits 4 in off the window wall; the wardrobe has to "
                                 "be emptied and moved in sections"],
           ["Spend and effort", "₦95–195k (two hands, dolly, blind, deflector, bracket, hooks) · "
                                "1–2 days · needs two people"]],
          [4.2, 12.2], fontsize=8.4)
    para(doc, "This is the only option that follows from P3: the wardrobe is what holds the bed "
              "under the window, so moving the wardrobe is what lets the bed go.", size=9, italic=True)

    # -------------------------------------------------------------- 5
    h1(doc, "5. Which one")
    table(doc,
          ["", "Now", "Option 1", "Option 2", "Option 3"],
          [["Bed", "Head on the window wall", "Unchanged", "NE corner, head east",
            "Head on the west wall"],
           ["Wardrobe", "West wall", "West wall", "West wall", "South wall"],
           ["TV", "In the door swing", "South wall bracket", "South wall bracket",
            "East wall bracket, dead ahead"],
           ["Window usable", "No", "Top pane only", "Yes, sash clear", "Yes, fully clear"],
           ["Door opens flat", "No", "Yes", "Yes", "Yes"],
           ["Largest clear floor", "4.80 m²", "4.80 m²", "5.73 m²", "6.19 m²"],
           ["Cost", "—", "₦40–90k", "₦55–115k", "₦95–195k"],
           ["Time", "—", "3–4 hours", "1 day", "1–2 days"],
           ["Help needed", "—", "No", "One person", "Two people"]],
          [3.5, 3.3, 3.2, 3.2, 3.2], fontsize=8.4)
    para(doc, "‘Largest clear floor’ is the biggest rectangle of floor you can stand in without "
              "stepping round furniture, measured off the plans in §4. It is the honest way to "
              "compare: the total clear floor is 8.1 m² in the first layout and 8.5 m² in the other "
              "three, but the shape of it is what you feel.", size=8.4, italic=True, colour=GREY)

    para(doc, "Recommendation.", bold=True, space_after=1)
    bullets(doc, [
        ("If you can get two people and a free day — do Option 3.",
         "It is the only one that fixes the cause rather than the symptom. You get 6.19 m² of "
         "uninterrupted floor (+29%), the whole window in front of open floor, and the TV straight "
         "in front of the bed. The wardrobe is the job: empty it, take it in sections, and give "
         "yourself a full day rather than an afternoon."),
        ("If the wardrobe cannot be emptied — do Option 2.",
         "The sash clears the headboard, the corridor widens to 74 in and the AC stops pointing at "
         "the pillow. Accept that the TV goes on the south wall and is watched at an angle."),
        ("If this weekend is all there is — do Option 1.",
         "It will not add floor and it will not fully open the window, but it stops the three "
         "things you notice every day: the door that will not open, the curtain on your face, and "
         "the cold air on your head."),
    ])
    para(doc, "Three things worth doing whatever you choose.", bold=True, space_after=1)
    bullets(doc, [
        "A roller blind instead of the curtain. A blind can be raised complete; a full-length "
        "curtain never can, because it has to hang somewhere when it is open.",
        "A deflector on the AC louvre (₦8–15k, clips on, no drilling). It sends the cold air along "
        "the ceiling so it mixes before it drops. This is the cheapest comfort improvement in the "
        "whole study and it does not depend on the layout at all.",
        "A hook rail on the wall and two lidded boxes that fit the shelf column. Storage that closes "
        "is the difference between a wardrobe and a pile.",
    ])

    # -------------------------------------------------------------- 6
    h1(doc, "6. Before you move anything")
    para(doc, "Six checks, in the order they can change the plan. The first two could change which "
              "option is even possible.")
    table(doc,
          ["Check", "Why it matters", "What to do"],
          [["1. Which way the bathroom door swings", "The plans assume it swings into the bathroom. "
            "If it swings into the bedroom, the 88 in of south wall shrinks and Option 3's wardrobe "
            "no longer fits there", "Open it and watch the leaf. If it swings in, Option 3 puts the "
            "wardrobe on the east wall instead — tell me and I will redraw"],
           ["2. Is the wardrobe one piece or three?", "The video shows an open shelf column and a "
            "two-door unit, so it is almost certainly modular", "Measure each section and check for "
            "joining bolts at the top. Modular means it moves in an hour; one piece means three "
            "people, the door off its hinges and a dolly"],
           ["3. What kind of window is it?", "A sliding sash, a casement and a louvre need three "
            "different blinds, and only two of the three can be opened with the bed's side against "
            "the wall", "Open it fully and look at the frame. This decides Option 1's value"],
           ["4. Where does the AC drain?", "If the condensate runs down the wall behind the bed, "
            "moving the bed exposes the stain", "Look behind the headboard. A drip tray or a short "
            "hose is a small job but it is a job"],
           ["5. Which jamb is the entrance door hinged on?", "The plans assume the east jamb, so the "
            "leaf swings into the south-east corner", "Check it. If it is the west jamb the leaf "
            "sweeps the other way and the TV goes back where it was"],
           ["6. Are the walls plaster or board?", "Decides whether a TV bracket needs a stud or a "
            "rawl plug", "Tap along the wall where the bracket will go"]],
          [4.4, 6.4, 5.7], fontsize=8.0)

    para(doc, "The 90-minute sequence, for any of the three.", bold=True, space_after=1)
    table(doc,
          ["Min", "Do this"],
          [["0–15", "Empty the floor. Take everything that is not furniture out of the room and put "
                    "it in the corridor — boxes, bags, the things on the TV stand"],
           ["15–35", "Move the bed. Two people, lift rather than drag, one corner at a time. Put it "
                     "where the plan says before you put anything on it"],
           ["35–50", "Move the TV and its stand (or fit the bracket). Check the door opens flat "
                     "before you commit — 32 in of swing, no exceptions"],
           ["50–65", "Fit the blind. Measure the reveal, not the old curtain rail, and mount it high "
                     "enough that the rolled blind sits above the headboard"],
           ["65–80", "Fit the AC deflector and put the fan where the plan puts it, clear of the "
                     "walking line"],
           ["80–90", "Put the storage back: folded things in the wardrobe in boxes, everything else "
                     "on the hook rail — not on the wardrobe door, and not on the floor"]],
          [1.6, 14.8], fontsize=8.4)

    # -------------------------------------------------------------- 7
    h1(doc, "7. Shopping list (indicative, Lagos, November 2026)")
    table(doc,
          ["Item", "Band", "Which option"],
          [["Roller blind, 54 in wide, blackout or dim-out", "₦25–45k", "All three"],
           ["AC louvre deflector, clip-on", "₦8–15k", "All three"],
           ["Swivel TV wall bracket", "₦12–25k", "All three"],
           ["Hook rails ×2 and a pack of screws", "₦5–12k", "All three"],
           ["Two lidded boxes sized to the shelf column", "₦8–20k", "All three"],
           ["Furniture dolly hire, or felt pads and two blankets", "₦8–20k", "Option 3"],
           ["Two hands for half a day (wardrobe)", "₦30–60k", "Option 3"],
           ["Clip-on fan for the window ledge, if the standing fan is on its way out", "₦18–30k",
            "Optional"]],
          [9.4, 3.4, 3.6], fontsize=8.4)
    para(doc, "Prices are a planning guide, not a quote — Lagos prices for these items move a lot "
              "month to month, so ask two suppliers before committing. Nothing here is structural, "
              "and everything except the dolly and the labour can be carried home in a car boot.",
         size=8.6, italic=True, colour=GREY)

    # -------------------------------------------------------------- appendix
    h1(doc, "Appendix A — the room as it is now, drawn")
    figure(doc, os.path.join(PLANS, "plan_0_existing.png"),
           "The existing arrangement to scale. The numbers match the six problems in §2.", width=13.2)
    keytitle(doc)
    keylist(doc, room_plans.KEYS["existing"])

    h1(doc, "Appendix B — how this was prepared, and what it assumes")
    para(doc, "The dimensions are yours: 168 × 120 in room, 72 × 72 in bed, 84 × 22 in wardrobe at "
              "90 in high, one window, one AC, one TV stand, a bathroom door west of the entrance "
              "door, and an entrance door that opens into the room. Nothing here is measured off "
              "the video.")
    para(doc, "Positions are read from a 39-second hand-held pan, so the two things worth checking "
              "against the room are the ones that are easiest to get wrong from a video: the "
              "window's west edge sits about 7 ft from the west wall and its east edge about 2 ft "
              "6 in from the east wall, and the AC hangs on the same wall just west of the window, "
              "about 7 ft up. If either is materially different, "
              "send me the corrected position and I will redraw all four plans — they are generated "
              "from a single script, so it is a two-line change, not a redraw.")
    para(doc, "The sill and headboard heights (36 in and 40 in) are typical values rather than "
              "measured ones, and they carry the argument in P1: if the sill is higher than the "
              "headboard, the window can be opened as it stands and Option 1 gets stronger. Measure "
              "both before you buy the blind; a blind that stops below the sash is money wasted.")
    para(doc, "The three clear-floor figures in §5 are computed from the plan rectangles, not judged "
              "by eye: total clear floor is 13.01 m² less the furniture footprint (4.91 m² now, "
              "4.54 m² once the TV stand is bracketed), and the ‘largest clear rectangle’ is the "
              "biggest furniture-free rectangle inside the walls, found by scanning the plan at 2 in "
              "resolution. It excludes the fan, which is 18 in across and moves with a foot.")
    para(doc, "No allowance is made for skirting boards, the wardrobe plinth, wall thickness at the "
              "reveals, or the ceiling height. None of them changes an option; all of them will "
              "change a cut list, so measure on site before anything is drilled.", space_after=2)

    page_footer(doc)
    doc.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    build()
