# The ticket poster in the email (brand/mail7-*): Lymm's poster from page 3 of their PDF, with no writing on it, and the
# guest's QR + name a little higher than before (QR top ~150px down, just under the logo). Cut into slices so it holds
# together in every email app:
#   mail7-top.jpg      600 x 136, above the QR row
#   mail7-left/-mid/-right.jpg   the QR row, 280 tall; the QR and name sit on top of -mid.jpg
#   mail7-bottom.jpg   600 x 334, below the QR row
# Columns of the QR row: A = 200|200|200 (QR centred); B = 32|200|368 (QR lined up with the logo's left edge), saved
# as mail7b-left/-mid/-right.jpg.
# Run: python3 tools/make-email-poster.py OUT_DIR PAGE3_PNG
# PAGE3_PNG: page 3 of Lymm's email PDF at 1200x1500 (pdftoppm -f 3 -l 3 -scale-to-x 1200 -scale-to-y 1500 -png).
# Images are 2x. If the sizes change, change them in apps-script/src/main.gs too.
import sys
from PIL import Image
out, page = sys.argv[1:3]
pg = Image.open(page).convert('RGB')
q = dict(quality=80, optimize=True, progressive=True)
T, ROW = 136, 280                       # 1x
pg.crop((0, 0, 1200, T * 2)).save(out + '/mail7-top.jpg', **q)
pg.crop((0, (T + ROW) * 2, 1200, 1500)).save(out + '/mail7-bottom.jpg', **q)
for pre, cols in (('mail7', (200, 200, 200)), ('mail7b', (32, 200, 368))):
    x = 0
    for n, w in zip(('left', 'mid', 'right'), cols):
        pg.crop((x * 2, T * 2, (x + w) * 2, (T + ROW) * 2)).save(out + '/%s-%s.jpg' % (pre, n), **q); x += w
print('top 600x%d, row %d tall, bottom 600x%d' % (T, ROW, 750 - T - ROW))
