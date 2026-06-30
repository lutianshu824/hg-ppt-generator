#!/usr/bin/env python3
"""geometry_page.py — GeoKit 兜底整页生成（header + 几何形 + 图标 + 标签）。
当 route_geometry 返回 mode='geokit'(无匹配 framework 模板) 时调用。
样式对齐 hg-ppt-generator 标准(海光灰底+红条 header+标准色)。
"""
import os, sys, math
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import page_builder as PB
from page_builder import P, header, blank_slide, E, RED, WHITE, INK, GRAY
from ppt_geometry import GeoKit, icon_list

def _labels(items, n):
    """规整 items -> [(label, icon)] 长度 n。items 可为 [str] 或 [{label,icon}]。"""
    out=[]
    for i in range(n):
        it = items[i] if items and i < len(items) else None
        if isinstance(it, dict): out.append((it.get("label",f"要素{i+1}"), it.get("icon")))
        elif isinstance(it, str): out.append((it, None))
        else: out.append((f"要素{i+1}", None))
    return out

def build_geometry_page(spec, prs=None, output_path=None):
    """spec={archetype,title,subtitle?,page_no?,sidebar?,items:[...],colors?,icons?}.
    prs 给定则加页到该 prs；否则 blank_slide 起新。返回 (prs, slide)。"""
    arch=spec["archetype"]; items=spec.get("items",[])
    icons=spec.get("icons") or [it.get("icon") for it in items if isinstance(it,dict) and it.get("icon")]
    if not icons:  # 没指定图标 → 从库取一批占位（实际用时按 icons_hint 选）
        lib=icon_list(); icons=[lib[(i*37)%len(lib)] for i in range(max(len(items),8))] if lib else None
    if prs is None:
        prs, s = blank_slide()
    else:
        s = prs.slides.add_slide(prs.slide_layouts[PB.CONTENT_LAYOUT])
        for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    p=P(s); kit=GeoKit()
    header(p, spec.get("title","几何图"), spec.get("subtitle",""),
           spec.get("page_no",""), spec.get("sidebar","几何"))

    n=len(items) or {"donut":6,"sunburst":8,"funnel":4,"hub":4,"ladder":5,
                     "cylinder_stack":3,"pyramid_inverted":3,"mountain":5}.get(arch,5)
    lbls=_labels(items, n)

    if arch=="donut":
        cx,cy,r=640,380,200
        kit.donut(s,cx,cy,r,n=n,icons=icons[:n])
        for k,(lab,_) in enumerate(lbls):
            a=math.radians(-90+(k+0.5)*360/n); lr=r+34
            p.para(cx+lr*math.cos(a)-70, cy+lr*math.sin(a)-12, 140, 24, lab, 11, True, INK, align=PP_ALIGN.CENTER)
    elif arch=="sunburst":
        cx,cy,r=640,560,330
        kit.sunburst(s,cx,cy,r,n=n,icons=icons[:n])
        for k,(lab,_) in enumerate(lbls):
            a=math.radians(180+(k+0.5)*180/n); lr=r+26
            p.para(cx+lr*math.cos(a)-60, cy+lr*math.sin(a)-10, 120, 22, lab, 10, True, INK, align=PP_ALIGN.CENTER)
    elif arch=="funnel":
        cx=440; ty=130; h=300; tw=300; bw=80
        kit.funnel(s,cx,ty,n=n,top_w=tw,bot_w=bw,height=h)
        bh=h/n
        for k,(lab,_) in enumerate(lbls):
            yy=ty+k*bh
            p.para(cx+tw/2+40, yy+bh/2-14, 360, 28, lab, 12, True, INK)
    elif arch=="hub":
        kit.hub(s,640,380,n_per_side=max(1,n//2))
        # labels into side columns
        ys=[380-200+ i*(400/max(n//2-1,1)) for i in range(n//2)] if n>=2 else [380]
        i=0
        for colx in (66,):  # left labels
            for yy in ys:
                if i<len(lbls): p.para(colx,yy-14,224,28,lbls[i][0],11,True,INK); i+=1
        for colx in (1280-66-235,):
            for yy in ys:
                if i<len(lbls): p.para(colx,yy-14,235,28,lbls[i][0],11,True,INK); i+=1
    elif arch=="ladder":
        x0=170;y0=560;xs=234;ys=-58
        kit.ladder(s,x0=x0,y0=y0,n=n,x_step=xs,y_step=ys,icons=icons[:n])
        for k,(lab,_) in enumerate(lbls):
            x=x0+k*xs; y=y0+k*ys
            p.para(x-70,y-78,140,24,lab,11,True,INK,align=PP_ALIGN.CENTER)
    elif arch=="cylinder_stack":
        kit.cylinder_stack(s,420,150,n=n,w=300,body_h=90)
        y=150
        for k,(lab,_) in enumerate(lbls):
            p.para(620,y+30,520,28,lab,12,True,INK); y+=90+14
    elif arch=="pyramid_inverted":
        kit.pyramid_inverted(s,440,150,n=n,top_w=360,height=260)
        bh=260/n
        for k,(lab,_) in enumerate(lbls):
            p.para(660,150+k*bh+bh/2-14,500,28,lab,12,True,INK)
    elif arch=="mountain":
        kit.mountain(s); kit.ladder(s,x0=160,y0=600,n=n,icons=icons[:n])
    else:
        p.para(120,330,1040,40,f"[{arch}] 暂无 GeoKit 兜底，请用模板",14,True,GRAY)

    if output_path: prs.save(output_path)
    return prs, s


if __name__=="__main__":
    spec=dict(archetype="donut", title="新产品开发六大核心策略", subtitle="缺一不可 · 闭环驱动增长",
              page_no="03", sidebar="核心策略",
              items=["产品组合","用户满足","做产品IP","成本价格","购买理由","特色创新"])
    out="/private/tmp/claude-501/-Users-lutianshu/3dc4b1f2-28b5-480f-92b2-840d3d307b14/scratchpad/geopage_demo.pptx"
    build_geometry_page(spec, output_path=out); print("saved", out)
