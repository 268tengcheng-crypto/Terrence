# -*- coding: utf-8 -*-
"""轻量 pptx -> PNG 预览渲染器（用于本地视觉校验）。
仅近似还原：矩形/圆角矩形/椭圆/梯形/箭头/连线/文本框/图表占位。"""
import sys
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
SCALE = 130.0 / 914400  # px per EMU  (~1733x975)

prs = Presentation(sys.argv[1] if len(sys.argv)>1 else "立芯科技_PreIPO_融资路演.pptx")
W = int(prs.slide_width*SCALE); H = int(prs.slide_height*SCALE)
_fc = {}
def font(pt, bold=False):
    px = max(8, int(pt*SCALE*914400/72*1.0))
    key=(px,bold)
    if key not in _fc:
        _fc[key]=ImageFont.truetype(FONT, px)
    return _fc[key]

def col(rgb, default=None):
    if rgb is None: return default
    return (rgb[0],rgb[1],rgb[2])

def shape_fill(sh):
    try:
        if sh.fill.type is None: return None
        if sh.fill.type==1:  # solid
            return col(sh.fill.fore_color.rgb)
    except Exception:
        return None
    return None

def shape_line(sh):
    try:
        if sh.line.fill.type==1:
            return col(sh.line.color.rgb)
    except Exception:
        return None
    return None

def emu(v): return int(v*SCALE)

def draw_text(d, sh, x,y,w,h):
    tf = sh.text_frame
    # vertical anchor
    anchor = tf.vertical_anchor
    paras=[]
    for p in tf.paragraphs:
        runs=[(r.text, r.font.size.pt if r.font.size else 12, col(r.font.color.rgb,(30,30,30)) if r.font.color and r.font.color.type else (30,30,30), bool(r.font.bold)) for r in p.runs]
        if not runs and p.text:
            runs=[(p.text,12,(30,30,30),False)]
        align=p.alignment
        paras.append((runs,align))
    # measure
    line_hs=[]
    for runs,align in paras:
        mh=max([font(r[1],r[3]).size for r in runs], default=int(12*SCALE*914400/72))
        line_hs.append(int(mh*1.35))
    total=sum(line_hs)
    if anchor==MSO_ANCHOR.MIDDLE: cy=y+(h-total)//2
    elif anchor==MSO_ANCHOR.BOTTOM: cy=y+h-total
    else: cy=y+int(4*SCALE*914400/72)
    for (runs,align),lh in zip(paras,line_hs):
        widths=[]
        tw=0
        for txt,sz,c,b in runs:
            f=font(sz,b); bb=d.textbbox((0,0),txt,font=f); ww=bb[2]-bb[0]
            widths.append(ww); tw+=ww
        if align==PP_ALIGN.CENTER: cx=x+(w-tw)//2
        elif align==PP_ALIGN.RIGHT: cx=x+w-tw
        else: cx=x
        for (txt,sz,c,b),ww in zip(runs,widths):
            f=font(sz,b)
            d.text((cx,cy),txt,font=f,fill=c)
            cx+=ww
        cy+=lh

def render(slide, idx):
    img=Image.new("RGB",(W,H),(255,255,255))
    d=ImageDraw.Draw(img)
    for sh in slide.shapes:
        try: x,y,w,h=emu(sh.left),emu(sh.top),emu(sh.width),emu(sh.height)
        except Exception: continue
        st=sh.shape_type
        if st==MSO_SHAPE_TYPE.AUTO_SHAPE:
            f=shape_fill(sh); l=shape_line(sh)
            name=(sh.name or "")
            try: ast=sh.adjustments
            except: ast=None
            if "Oval" in name:
                d.ellipse([x,y,x+w,y+h],fill=f,outline=l,width=2 if l else 0)
            elif "Trapezoid" in name:
                # narrow at bottom (rotated 180 in deck)
                inset=int(w*0.22)
                d.polygon([(x+inset,y),(x+w-inset,y),(x+w,y+h),(x,y+h)],fill=f,outline=l)
            elif "Chevron" in name or "Arrow" in name:
                d.rectangle([x,y,x+w,y+h],fill=f,outline=l)
            else:
                r=min(18,int(min(w,h)*0.3)) if "Rounded" in name else 0
                if r>0:
                    d.rounded_rectangle([x,y,x+w,y+h],radius=r,fill=f,outline=l,width=2 if l else 1)
                else:
                    d.rectangle([x,y,x+w,y+h],fill=f,outline=l,width=2 if l else 1)
            if sh.has_text_frame and sh.text_frame.text.strip():
                draw_text(d,sh,x+6,y,w-12,h)
        elif st==MSO_SHAPE_TYPE.TEXT_BOX:
            if sh.text_frame.text.strip():
                draw_text(d,sh,x,y,w,h)
        elif st==MSO_SHAPE_TYPE.LINE or sh.name.startswith("Connector") or sh.name.startswith("Straight"):
            l=shape_line(sh) or (180,180,180)
            d.line([x,y,x+w,y+h],fill=l,width=2)
        elif st==MSO_SHAPE_TYPE.CHART:
            d.rectangle([x,y,x+w,y+h],fill=(245,247,251),outline=(180,190,205),width=1)
            d.text((x+8,y+8),"[ 图表 CHART ]",font=font(11,True),fill=(120,130,150))
        else:
            f=shape_fill(sh)
            if f: d.rectangle([x,y,x+w,y+h],fill=f)
            if sh.has_text_frame and sh.text_frame.text.strip():
                draw_text(d,sh,x,y,w,h)
    out=f"/tmp/claude-0/-home-user-Terrence/c6ffb156-77a3-58a0-b7d0-0d3e439cc775/scratchpad/png/slide_{idx:02d}.png"
    img.save(out)
    return out

import os
os.makedirs("/tmp/claude-0/-home-user-Terrence/c6ffb156-77a3-58a0-b7d0-0d3e439cc775/scratchpad/png",exist_ok=True)
for i,sl in enumerate(prs.slides,1):
    render(sl,i)
print("rendered",len(prs.slides._sldIdLst),"slides")
