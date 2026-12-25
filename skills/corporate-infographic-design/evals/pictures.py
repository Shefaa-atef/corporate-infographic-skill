"""Pictures drawn for the tests (the skill ships none), and a switch that keeps the tests off the internet."""
import os
import tempfile

from PIL import Image, ImageDraw, ImageFilter

os.environ["SKILL_OFFLINE"] = "1"
_DIR = tempfile.mkdtemp(prefix="skill_test_pictures_")


def cutout_png(name: str = "object") -> str:
    """A simple object on a transparent background; the name decides its shape and colour."""
    path = os.path.join(_DIR, f"{name}.png")
    if not os.path.isfile(path):
        k = sum(map(ord, name))
        w, h = (900, 420) if any(q in name for q in ("bus", "van", "bicycle", "tram")) else (520, 700)
        im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle([20, 20, w - 20, h - 20], 90, fill=(60 + k % 150, 40 + k * 7 % 170, 50 + k * 13 % 160, 255))
        d.ellipse([w * 0.3, h * 0.3, w * 0.6, h * 0.7], fill=(240, 236, 228, 255))
        im.save(path)
    return path


def photo_jpg(name: str = "photo", calm: str = "left") -> str:
    """A landscape photo stand-in: busy everywhere except on the calm side ("none": busy everywhere)."""
    path = os.path.join(_DIR, f"{name}_{calm}.jpg")
    if not os.path.isfile(path):
        noise = Image.effect_noise((1600, 900), 120).convert("RGB")
        if calm != "none":
            flat = Image.new("RGB", (1600, 900), (70, 110, 140))
            box = {"left": (0, 0, 900, 900), "right": (700, 0, 1600, 900), "top": (0, 0, 1600, 460)}[calm]
            noise.paste(flat.crop(box), box[:2])
        noise.filter(ImageFilter.GaussianBlur(1)).save(path, quality=90)
    return path
