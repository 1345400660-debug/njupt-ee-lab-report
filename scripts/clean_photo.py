# -*- coding: utf-8 -*-
"""
Image helpers for lab reports:
  - crop / brighten oscilloscope photos
  - remove a student-number watermark by cloning a clean donor patch
  - crop a scope photo down to the graticule only (so contradictory numbers
    in the measurement table are not shown)

Requires Pillow (already installed in the DSH environment).
"""

from PIL import Image, ImageEnhance


def crop(src, box, out, quality=93):
    """box = (left, top, right, bottom) in pixels."""
    im = Image.open(src).convert("RGB").crop(box)
    im.save(out, quality=quality)
    return im.size


def brighten(src, out, brightness=1.28, contrast=1.18, quality=93):
    im = Image.open(src).convert("RGB")
    im = ImageEnhance.Brightness(im).enhance(brightness)
    im = ImageEnhance.Contrast(im).enhance(contrast)
    im.save(out, quality=quality)
    return im.size


def remove_blue_watermark(src, out, region, shift=600, margin=6, quality=95):
    """
    Remove blue student-number text (e.g. BXXXXXXXX姓名) from a screenshot.

    region = (left, top, right, bottom) search window that contains only the
             watermark (bottom-left corner of a Multisim canvas).
    shift  = horizontal offset (pixels) to a clean donor patch of the same size.
    """
    im = Image.open(src).convert("RGB")
    W, H = im.size
    px = im.load()
    x0r, y0r, x1r, y1r = region
    xs, ys = [], []
    for y in range(y0r, min(y1r, H)):
        for x in range(x0r, min(x1r, W)):
            r, g, b = px[x, y]
            if b > 110 and b - r > 45 and b - g > 45:      # blue text
                xs.append(x)
                ys.append(y)
    if not xs:
        im.save(out, quality=quality)
        return None
    box = (max(0, min(xs) - margin), max(0, min(ys) - margin),
           min(W, max(xs) + margin + 1), min(H, max(ys) + margin + 1))
    for dx in (shift, -shift):
        if box[0] + dx >= 0 and box[2] + dx <= W:
            donor = im.crop((box[0] + dx, box[1], box[2] + dx, box[3]))
            im.paste(donor, (box[0], box[1]))
            break
    im.save(out, quality=quality)
    return box
