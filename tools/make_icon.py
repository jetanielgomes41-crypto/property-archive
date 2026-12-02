"""Draws the program icon (a house with the Eiger red record dot) so no image file has to be stored in the repository."""
import os
from PIL import Image, ImageDraw

here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = 1024
RED, WHITE, GLACIER, SHADOW, BLACK = (255, 0, 0, 255), (255, 255, 255, 255), (184, 184, 184, 255), (77, 77, 77, 255), (0, 0, 0, 255)
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle((40, 40, S - 40, S - 40), radius=200, fill=BLACK, outline=SHADOW, width=18)
d.polygon([(512, 190), (170, 480), (170, 530), (250, 530), (250, 840), (450, 840), (450, 640), (574, 640), (574, 840), (774, 840),
           (774, 530), (854, 530), (854, 480)], fill=WHITE)
d.rounded_rectangle((300, 570, 400, 670), radius=14, fill=GLACIER)
d.rounded_rectangle((624, 570, 724, 670), radius=14, fill=GLACIER)
d.ellipse((650, 150, 810, 310), fill=RED, outline=BLACK, width=22)
img.save(os.path.join(here, "icon.png"))
img.save(os.path.join(here, "icon.ico"), sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print("icon made")
