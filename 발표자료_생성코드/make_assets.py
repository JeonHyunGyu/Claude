from PIL import Image, ImageDraw, ImageFont, ImageEnhance
IMG="/tmp/claude-0/-home-user-Claude/177abced-aef9-5bcb-9a49-ae927b3bfe10/images/"
FONT="/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
BLUE=(1,65,149)
S=2  # 업스케일
m=Image.open(IMG+"2.webp").convert("RGB")
x0,y0,x1,y1=150,30,2000,1000
m=m.crop((x0,y0,x1,y1)).resize(((x1-x0)*S,(y1-y0)*S),Image.LANCZOS)
# 지도를 옅게 (주석이 잘 보이도록)
m=ImageEnhance.Color(m).enhance(0.35)
white=Image.new("RGB",m.size,(255,255,255))
m=Image.blend(m,white,0.45).convert("RGBA")
def P(x,y): return ((x-x0)*S,(y-y0)*S)
pts={"강남역":(308,735),"국기원입구":(500,661),"역삼역":(716,578),
     "센터필드":(1005,469),"선릉역":(1310,352),"포스코사거리":(1592,245)}
samsung=(1955,105)
ov=Image.new("RGBA",m.size,(0,0,0,0)); d=ImageDraw.Draw(ov)
# 제외 구간 (점선)
a=P(*pts["포스코사거리"]); b=P(*samsung)
n=22
for i in range(n):
    if i%2==0:
        t0=i/n; t1=(i+1)/n
        d.line([(a[0]+(b[0]-a[0])*t0,a[1]+(b[1]-a[1])*t0),(a[0]+(b[0]-a[0])*t1,a[1]+(b[1]-a[1])*t1)],fill=(150,150,150,255),width=14)
# 분석 구간
names=list(pts)
d.line([P(*pts[k]) for k in names],fill=BLUE+(255,),width=22,joint="curve")
f=ImageFont.truetype(FONT,76); fs=ImageFont.truetype(FONT,58)
for k in names:
    x,y=P(*pts[k]); r=24
    d.ellipse([x-r,y-r,x+r,y+r],fill=(255,255,255,255),outline=BLUE+(255,),width=10)
# 라벨 (위/아래 교대)
offs={"강남역":(-60,70),"국기원입구":(-180,-170),"역삼역":(-60,70),"센터필드":(-160,-170),"선릉역":(-50,70),"포스코사거리":(-230,-170)}
for k in names:
    x,y=P(*pts[k]); ox,oy=offs[k]
    tw=d.textlength(k,font=f)
    bx,by=x+ox,y+oy
    d.rounded_rectangle([bx-20,by-12,bx+tw+20,by+92],radius=16,fill=(255,255,255,235),outline=BLUE+(255,),width=4)
    d.text((bx,by),k,font=f,fill=(17,17,17,255))
# 삼성역 라벨
x,y=P(*samsung)
t="삼성역 방면 제외 (공사 영향)"
tw=d.textlength(t,font=fs)
d.rounded_rectangle([x-tw-60,y+40,x-20,y+130],radius=14,fill=(255,255,255,235),outline=(150,150,150,255),width=4)
d.text((x-tw-40,y+50),t,font=fs,fill=(90,90,90,255))
# 범례
lx,ly=60,m.size[1]-230
d.rounded_rectangle([lx-30,ly-30,lx+1350,ly+190],radius=20,fill=(255,255,255,240))
d.line([(lx,ly+25),(lx+120,ly+25)],fill=BLUE+(255,),width=22)
d.text((lx+150,ly),"분석 구간 (5개 구간 × 양방향 = 10개 링크)",font=fs,fill=(17,17,17,255))
for i in range(3): d.line([(lx+i*48,ly+130),(lx+i*48+26,ly+130)],fill=(150,150,150,255),width=14)
d.text((lx+150,ly+96),"분석 제외 구간",font=fs,fill=(17,17,17,255))
m=Image.alpha_composite(m,ov).convert("RGB")
m.save("assets/map.jpg",quality=90)
print("map",m.size)
# 로고: 여백 자르기
for src,dst in [("3.png","seal.png"),("4.png","symbol.png"),("5.webp","wordmark.png")]:
    im=Image.open(IMG+src).convert("RGBA")
    im=im.crop(im.getbbox()); im.save("assets/"+dst); print(dst,im.size)
