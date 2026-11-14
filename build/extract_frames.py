#!/usr/bin/env python3
"""
Pull the stills the study needs out of 'Room video.mp4'.

No ffmpeg on this machine, so PyAV decodes and Pillow writes.  The video is a
39-second hand-held pan of one bedroom; only two frames end up in the report,
side by side, as 'stills_existing.png'.
"""
import os
import av
from PIL import Image

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VIDEO = os.path.join(ROOT, "Room video.mp4")
OUT = os.path.join(ROOT, "deliverables", "04_plans")
TMP = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".frames")

WANT = {5.2: "ac_and_curtain.png", 10.4: "wardrobe.png", 23.4: "door.png"}


def main():
    os.makedirs(TMP, exist_ok=True)
    os.makedirs(OUT, exist_ok=True)
    container = av.open(VIDEO)
    stream = container.streams.video[0]
    left = dict(WANT)
    for frame in container.decode(stream):
        if frame.time is None:
            continue
        for t in list(left):
            if abs(frame.time - t) <= 0.09:
                img = frame.to_image()
                img.save(os.path.join(TMP, left[t]))
                del left[t]
        if not left:
            break

    a = Image.open(os.path.join(TMP, "ac_and_curtain.png")).crop((0, 0, 392, 470))
    b = Image.open(os.path.join(TMP, "wardrobe.png")).crop((0, 40, 392, 620))
    gap = 16
    h = max(a.height, b.height)
    sheet = Image.new("RGB", (a.width + b.width + gap, h), "white")
    sheet.paste(a, (0, h - a.height))
    sheet.paste(b, (a.width + gap, h - b.height))
    path = os.path.join(OUT, "stills_existing.png")
    sheet.save(path)
    print("wrote", path, sheet.size)


if __name__ == "__main__":
    main()
