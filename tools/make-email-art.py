# Draws the fixed lettering of the ticket email in Lymm's font (DynaPuff SemiBold):
#   brand/mail4-top.jpg      the top of the poster with "SCREENSHOT THIS IMAGE, ..." above the QR
#   brand/mail4-onetime.png  "ONE TIME USE BARCODE" under the guest's name (transparent)
#   brand/mail4-bottom-*.jpg  the bottom of the poster with the Location link drawn in, cut so the link is its own image
# Run: python3 tools/make-email-art.py OUT_DIR PAGE3_PNG FONT_WOFF2
# PAGE3_PNG: page 3 of Lymm's email PDF at 1200x1500 (pdftoppm -f 3 -l 3 -scale-to-x 1200 -scale-to-y 1500 -png).
# If you change the sizes printed at the end, change them in apps-script/src/main.gs too.
import sys
from PIL import Image, ImageDraw, ImageFont
out, page, FONT = sys.argv[1:4]
C = (201, 175, 151)
pg = Image.open(page).convert('RGB')
q = dict(quality=80, optimize=True, progressive=True)

# 1. ONE TIME USE BARCODE, drawn at 3x, shown at 1x, fitted to the 200px panel.
S, text = 3, 'ONE TIME USE BARCODE'
size = 15
while ImageFont.truetype(FONT, size * S).getlength(text) / S > 176: size -= 0.5
f = ImageFont.truetype(FONT, size * S)
asc, desc = f.getmetrics()
w, h = round(f.getlength(text) / S), round((asc + desc) / S)
im = Image.new('RGBA', (w * S, h * S), (0, 0, 0, 0))
ImageDraw.Draw(im).text((0, 0), text, font=f, fill=C + (255,))
im.save(out + '/mail4-onetime.png', optimize=True)
print('onetime', w, h, 'font', size)

# 1b. Top of the poster with the screenshot reminder above the QR, centred, in capitals.
top = pg.crop((0, 0, 1200, 340))
dt = ImageDraw.Draw(top)
ft = ImageFont.truetype(FONT, 30)
for i, t in enumerate(['SCREENSHOT THIS IMAGE,', 'THERE MAY BE NO SIGNAL AT THE ENTRANCE']):
    dt.text((600 - ft.getlength(t) / 2, 248 + i * 42), t, font=ft, fill=(231, 215, 179))
top.save(out + '/mail4-top.jpg', **q)
top.resize((600, 170)).save(out + '/preview-top.png')

# 2. Bottom of the poster (page rows 900-1500 at 2x = 600x300 in the email) with the Location link, bottom left.
bot = pg.crop((0, 900, 1200, 1500))
d = ImageDraw.Draw(bot)
fl = ImageFont.truetype(FONT, 30)
X, Y = 110, 150                      # 2x pixels: where the old rules started
lines = ['Location:', 'https://maps.app.goo.gl/', 'SXgK2C3LaxhaaQ9t5?g_st=ipc']
for i, t in enumerate(lines): d.text((X, Y + i * 42), t, font=fl, fill=C)
# Cut so the link area (x 0-LW, y A-B, at 1x) is a separate image that can be wrapped in a link.
A, B, LW = 64, 140, 300               # 1x
bot.crop((0, 0, 1200, A * 2)).save(out + '/mail4-bottom-top.jpg', **q)
bot.crop((0, A * 2, LW * 2, B * 2)).save(out + '/mail4-bottom-link.jpg', **q)
bot.crop((LW * 2, A * 2, 1200, B * 2)).save(out + '/mail4-bottom-right.jpg', **q)
bot.crop((0, B * 2, 1200, 600)).save(out + '/mail4-bottom-end.jpg', **q)
bot.resize((600, 300)).save(out + '/preview-bottom.png')
print('bottom cuts: top 600x%d, link %dx%d, right %dx%d, end 600x%d' % (A, LW, B - A, 600 - LW, B - A, 300 - B))

# 3. Clean poster (31 Dec): the ticket shows only the QR and the guest's name, so the top and bottom slices have no
#    lettering. The screenshot reminder is its own transparent image shown above the poster, in the email body.
pg.crop((0, 0, 1200, 340)).save(out + '/mail5-top.jpg', **q)
pg.crop((0, 900, 1200, 1500)).save(out + '/mail5-bottom.jpg', **q)
S = 2
fs = ImageFont.truetype(FONT, 15 * S)
lines = ['SCREENSHOT THIS IMAGE,', 'THERE MAY BE NO SIGNAL AT THE ENTRANCE']
lh = 21 * S
w = round(max(fs.getlength(t) for t in lines) / S) + 2
h = round(lh * len(lines) / S)
im = Image.new('RGBA', (w * S, h * S), (0, 0, 0, 0))
d = ImageDraw.Draw(im)
for i, t in enumerate(lines): d.text(((w * S - fs.getlength(t)) / 2, i * lh), t, font=fs, fill=(231, 215, 179, 255))
im.save(out + '/mail5-screenshot.png', optimize=True)
print('screenshot', w, h)
