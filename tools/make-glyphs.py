# Makes the ticket email's lettering: one transparent PNG per character, in Lymm's font (DynaPuff SemiBold),
# because email apps like Gmail can't show custom fonts. Run: python3 tools/make-glyphs.py path/to/dynapuff-latin-600-normal.woff2
# (font from the @fontsource/dynapuff npm package, OFL licence). Prints the width table to paste into main.gs.
import sys, json
from PIL import Image, ImageDraw, ImageFont
S = 3                       # drawn at 3x so it is sharp on phones; shown at 1x
SIZE = 19                   # font size in the email (matches the PDF)
COLOR = (201, 175, 151)
f = ImageFont.truetype(sys.argv[1], SIZE * S)
asc, desc = f.getmetrics()
H = round((asc + desc) / S)  # line height in the email
chars = "abcdefghijklmnopqrstuvwxyz0123456789-.' "
widths = {}
for ch in chars:
    w = max(1, round(f.getlength(ch) / S))
    im = Image.new('RGBA', (w * S, H * S), (0, 0, 0, 0))
    ImageDraw.Draw(im).text((0, (H * S - asc - desc) / 2), ch, font=f, fill=COLOR + (255,))
    im.save('brand/g/%x.png' % ord(ch), optimize=True)
    widths[ch] = w
print('var GLYPH_H = %d;' % H)
print('var GLYPHS = %s;' % json.dumps(widths, separators=(',', ':')))
