"""Reusable picture-slot helpers for copy-and-relabel decks.

User-specified rules:
  * the slot never moves - the new bitmap goes exactly where the reference deck
    put the picture (same left/top box); only the image content changes;
  * never stretch - the new image keeps its own aspect ratio (read with PIL) and
    is fitted into the old box, then centred inside it;
  * the vehicle slide has two fixed photo slots (left = id 60, right = id 62)
    that take two different angles of the same vehicle.

Usage (inside a copy-and-relabel generator):

    from deck_images import replace_picture_slot, replace_vehicle_photos

    replace_picture_slot(slide, old_picture_shape, "photos/.../exploded.jpg")
    replace_vehicle_photos(prs.slides[2], ["front.jpg", "rear.jpg"])
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image

# Vehicle-slide photo slots in the reference deck (shape ids on slide index 2).
VEHICLE_SLOT_IDS = (60, 62)
# Exploded-view slot on slide index 4.
EXPLODE_SLOT_ID = 87


def image_size_px(image_path) -> tuple[int, int]:
    with Image.open(image_path) as im:
        return im.size


def fit_into(image_path, box_w: int, box_h: int) -> tuple[int, int]:
    """Largest w x h that fits image_path inside (box_w, box_h), aspect kept."""
    iw, ih = image_size_px(image_path)
    scale = min(box_w / iw, box_h / ih)
    return int(iw * scale), int(ih * scale)


def find_by_id(slide, shape_id: int):
    for sh in slide.shapes:
        if sh.shape_id == shape_id:
            return sh
    raise KeyError(f"shape id {shape_id} not found on slide")


def replace_picture_slot(slide, old_shape, image_path, fit: bool = True):
    """Delete old_shape and drop image_path into the exact same box.

    The new picture is centred inside the old slot so the layout frame is
    unchanged even when the new image has a different aspect ratio.
    """
    image_path = Path(image_path)
    if not image_path.exists():
        raise FileNotFoundError(f"picture not found: {image_path}")

    if fit:
        w, h = fit_into(image_path, old_shape.width, old_shape.height)
    else:
        w, h = old_shape.width, old_shape.height

    left = old_shape.left + (old_shape.width - w) // 2
    top = old_shape.top + (old_shape.height - h) // 2

    old_shape._element.getparent().remove(old_shape._element)
    return slide.shapes.add_picture(str(image_path), left, top, w, h)


def replace_vehicle_photos(slide, paths):
    """Fill the two fixed vehicle slots with one or two photos.

    One path  -> both slots show that photo (a note is printed by the caller).
    Two paths -> left slot gets the first, right slot the second.
    """
    paths = [Path(p) for p in paths if p]
    if not paths:
        return []
    if len(paths) == 1:
        paths = [paths[0], paths[0]]
    made = []
    for sid, p in zip(VEHICLE_SLOT_IDS, paths):
        made.append(replace_picture_slot(slide, find_by_id(slide, sid), p))
    return made


def replace_exploded_photo(slide, image_path):
    """Swap the exploded-view photo on slide index 4."""
    return replace_picture_slot(slide, find_by_id(slide, EXPLODE_SLOT_ID), image_path)
