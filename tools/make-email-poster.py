# The ticket poster in the email (brand/mail8-*): the same NYE Marathon poster as the browser ticket (brand/poster.jpg,
# with "Jan 1st", the eye and "Riyadh" on the right), with only the guest's QR and name on it, on the left, where the
# browser ticket has them. Cut into slices so it holds together in every email app:
#   mail8-top.jpg                       600 x 370, above the QR row
#   mail8-left/-mid/-right.jpg          the QR row, 280 tall, cells 60 | 200 | 340; the QR and name sit on -mid.jpg
#   mail8-bottom.jpg                    600 x 150, below the QR row
# Run: python3 tools/make-email-poster.py OUT_DIR brand/poster.jpg
# Images are 2x. If the sizes change, change COLS / the image sizes in apps-script/src/main.gs too.
import sys
from PIL import Image
out, src = sys.argv[1:3]
pg = Image.open(src).convert('RGB').resize((1200, 1600), Image.LANCZOS)
q = dict(quality=82, optimize=True, progressive=True)
T, ROW, COLS = 370, 280, (60, 200, 340)   # 1x
pg.crop((0, 0, 1200, T * 2)).save(out + '/mail8-top.jpg', **q)
pg.crop((0, (T + ROW) * 2, 1200, 1600)).save(out + '/mail8-bottom.jpg', **q)
x = 0
for n, w in zip(('left', 'mid', 'right'), COLS):
    pg.crop((x * 2, T * 2, (x + w) * 2, (T + ROW) * 2)).save(out + '/mail8-%s.jpg' % n, **q); x += w
print('top 600x%d, row %d tall (%s), bottom 600x%d' % (T, ROW, '|'.join(map(str, COLS)), 800 - T - ROW))
