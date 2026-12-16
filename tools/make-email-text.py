# Draws Lymm's ticket message into the poster in their font (brand/mail3-text.jpg + mail3-bottom.jpg).
# Run: python3 tools/make-email-text.py OUT_DIR PAGE3_PNG FONT_WOFF2 EMOJI_TTF
# PAGE3_PNG: page 3 of Lymm's email PDF at 1200x1500 (pdftoppm -f 3 -l 3 -scale-to-x 1200 -scale-to-y 1500 -png).
# If you change the text here, change INTRO/LEAD/RULES/OUTRO in apps-script/src/main.gs too.
import sys
from PIL import Image, ImageDraw, ImageFont, ImageOps
pg=Image.open(sys.argv[2]).convert('RGB')
W=1200
FONT=sys.argv[3]
C=(201,175,151)
H1=ImageFont.truetype(FONT,40); B=ImageFont.truetype(FONT,32)
emo=ImageFont.truetype(sys.argv[4],109)
X0,X1=90,1110
def wrap(text,f,width):
    words=text.split(' '); lines=[]; cur=''
    for w in words:
        t=(cur+' '+w).strip()
        if f.getlength(t)<=width: cur=t
        else: lines.append(cur); cur=w
    lines.append(cur); return lines
blocks=[('h',"You're in! Get ready for a night to remember.",26),
 ('p',"This is your official entrance ticket. Please have it ready upon arrival and follow the guidelines below to ensure a smooth entry:",22),
 ('l',"Your barcode is unique and valid for one-time use only.",4),
 ('l',"Present your barcode at the entrance gate.",4),
 ('l',"A valid ID is required for entry.",4),
 ('l',"Your ticket is personal and non-transferable.",4),
 ('l',"Sharing the event location or your barcode with anyone else will result in automatic blacklisting.",22),
 ('p',"Respect the space, enjoy the music, embrace the vibe, and most importantly, HAVE FUN!",22),
 ('p',"See you on the dance floor!",0)]
lines=[]
for kind,t,gap in blocks:
    f=H1 if kind=='h' else B
    ls=wrap(t,f,X1-X0-(64 if kind=='h' else 0))
    for i,l in enumerate(ls): lines.append((f,l,kind, gap if i==len(ls)-1 else 0, kind=='h' and i==len(ls)-1))
LH={'h':52,'p':44,'l':44}
total=sum(LH[k]+g for f,l,k,g,o in lines)
pad=50
Hb=total+2*pad; Hb+=Hb%2; h=Hb//2
a=400
src=pg.crop((0,a,W,a+h))
band=Image.new('RGB',(W,Hb)); band.paste(ImageOps.flip(src),(0,0)); band.paste(src,(0,h))
# crossfade seams
F=48
topref=ImageOps.flip(pg.crop((0,900-F,W,900)))   # mirror of what is just above the seam
botref=pg.crop((0,900-F,W,900))                  # what naturally leads into row 900
for i in range(F):
    t=i/F
    r=band.crop((0,i,W,i+1)); band.paste(Image.blend(topref.crop((0,i,W,i+1)),r,t),(0,i))
    j=Hb-F+i
    r=band.crop((0,j,W,j+1)); band.paste(Image.blend(r,botref.crop((0,i,W,i+1)),t),(0,j))
d=ImageDraw.Draw(band)
y=pad
for f,l,k,g,owl in lines:
    d.text((X0,y),l,font=f,fill=C)
    if owl:
        w=f.getlength(l)
        e=Image.new('RGBA',(140,140),(0,0,0,0)); ImageDraw.Draw(e).text((0,0),'\U0001F989',font=emo,embedded_color=True)
        e=e.crop(e.getbbox()).resize((42,42),Image.LANCZOS); band.paste(e,(int(X0+w+12),y+3),e)
    y+=LH[k]+g
print('band', band.size, 'lines', [l for f,l,k,g,o in lines if k=='h'])
q=dict(quality=80, optimize=True, progressive=True)
band.save(sys.argv[1]+'/mail3-text.jpg',**q)
pg.crop((0,900,W,1500)).save(sys.argv[1]+'/mail3-bottom.jpg',**q)
