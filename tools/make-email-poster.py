# The ticket poster in the email (brand/mail6-*): Lymm's tall poster (logo, eye, teal, torn edges) with no writing,
# and the guest's QR + name in the vertical middle. The poster is cut into slices so it holds together in every email app:
#   mail6-top.jpg                          everything above the QR row
#   mail6-left.jpg, -mid.jpg, -right.jpg   the QR row (the QR and name sit on top of -mid.jpg)
#   mail6-bottom.jpg                       everything below the QR row
#   mail6-full.jpg                         the whole poster, for the browser ticket page (t.html)
# Run: python3 tools/make-email-poster.py OUT_DIR PAGE3_PNG
# PAGE3_PNG: page 3 of Lymm's email PDF at 1200x1500 (pdftoppm -f 3 -l 3 -scale-to-x 1200 -scale-to-y 1500 -png).
# Sizes are printed at 1x (the images are 2x). If they change, change them in apps-script/src/main.gs and t.html too.
import sys
from PIL import Image, ImageOps
out, page = sys.argv[1:3]
pg = Image.open(page).convert('RGB')
W = 1200
q = dict(quality=80, optimize=True, progressive=True)

# The plain stretch of texture that lengthens the poster (it held Lymm's message before), mirrored from rows 400+
# and cross-faded into the rows around it so there is no visible seam.
Hb = 788; h = Hb // 2; a = 400
src = pg.crop((0, a, W, a + h))
band = Image.new('RGB', (W, Hb)); band.paste(ImageOps.flip(src), (0, 0)); band.paste(src, (0, h))
F = 48
topref = ImageOps.flip(pg.crop((0, 900 - F, W, 900)))
botref = pg.crop((0, 900 - F, W, 900))
for i in range(F):
    t = i / F
    r = band.crop((0, i, W, i + 1)); band.paste(Image.blend(topref.crop((0, i, W, i + 1)), r, t), (0, i))
    j = Hb - F + i
    r = band.crop((0, j, W, j + 1)); band.paste(Image.blend(r, botref.crop((0, i, W, i + 1)), t), (0, j))

# Whole poster at 2x: top of page 3, its middle, the stretch, its bottom.
parts = [pg.crop((0, 0, W, 900)), band, pg.crop((0, 900, W, 1500))]
H = sum(p.height for p in parts)
full = Image.new('RGB', (W, H)); y = 0
for p in parts: full.paste(p, (0, y)); y += p.height

ROW = 560                      # QR row height at 2x (280 at 1x)
y0 = (H - ROW) // 2; y0 -= y0 % 2   # row centred on the poster
full.crop((0, 0, W, y0)).save(out + '/mail6-top.jpg', **q)
for i, n in enumerate(['left', 'mid', 'right']):
    full.crop((i * 400, y0, i * 400 + 400, y0 + ROW)).save(out + '/mail6-%s.jpg' % n, **q)
full.crop((0, y0 + ROW, W, H)).save(out + '/mail6-bottom.jpg', **q)
full.save(out + '/mail6-full.jpg', **q)
print('poster 600x%d: top 600x%d, row 3x200x%d, bottom 600x%d' % (H // 2, y0 // 2, ROW // 2, (H - y0 - ROW) // 2))
