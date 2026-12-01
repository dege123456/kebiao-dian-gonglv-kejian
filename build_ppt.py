# -*- coding: utf-8 -*-
# 新教科版（2024）九年级物理上册 第6章《电功率》22 页课件生成脚本（python-pptx）
# 运行：python build_ppt.py；依赖：python-pptx（pip install python-pptx）
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

NAVY=RGBColor(0x1F,0x4E,0x79); BLUE=RGBColor(0x2E,0x75,0xB6); LIGHT=RGBColor(0xDE,0xEA,0xF6)
ACCENT=RGBColor(0xC0,0x50,0x4D); DARK=RGBColor(0x26,0x2A,0x33); GRAY=RGBColor(0x59,0x5F,0x6B)
WHITE=RGBColor(0xFF,0xFF,0xFF); LINE=RGBColor(0xBD,0xD7,0xEE); FONT="微软雅黑"
SW,SH=Inches(13.333),Inches(7.5)
prs=Presentation(); prs.slide_width=SW; prs.slide_height=SH; BLANK=prs.slide_layouts[6]

def _font(run,size,color=DARK,bold=False,name=FONT):
    run.font.size=Pt(size); run.font.bold=bold; run.font.color.rgb=color; run.font.name=name
    rPr=run._r.get_or_add_rPr(); ea=rPr.find(qn('a:ea'))
    if ea is None: ea=rPr.makeelement(qn('a:ea'),{}); rPr.append(ea)
    ea.set('typeface',name)

def tb(slide,x,y,w,h,anchor=MSO_ANCHOR.TOP):
    box=slide.shapes.add_textbox(x,y,w,h); tf=box.text_frame; tf.word_wrap=True
    tf.vertical_anchor=anchor; return box,tf

def para(tf,text,size,color=DARK,bold=False,align=PP_ALIGN.LEFT,first=False,sb=6,sa=6):
    p=tf.paragraphs[0] if first and not tf.paragraphs[0].runs else tf.add_paragraph()
    p.alignment=align; p.space_before=Pt(sb); p.space_after=Pt(sa)
    r=p.add_run(); r.text=text; _font(r,size,color,bold); return p

def rect(slide,x,y,w,h,fill=None,line=None,shape=MSO_SHAPE.RECTANGLE):
    sp=slide.shapes.add_shape(shape,x,y,w,h); sp.shadow.inherit=False
    if fill is None: sp.fill.background()
    else: sp.fill.solid(); sp.fill.fore_color.rgb=fill
    if line is None: sp.line.fill.background()
    else: sp.line.color.rgb=line; sp.line.width=Pt(1.0)
    return sp

def hdr(slide,title,idx):
    rect(slide,Inches(0.55),Inches(0.45),Inches(0.16),Inches(0.62),fill=ACCENT)
    _,tf=tb(slide,Inches(0.85),Inches(0.38),Inches(10.5),Inches(0.8),MSO_ANCHOR.MIDDLE)
    para(tf,title,30,NAVY,bold=True,first=True,sb=0,sa=0)
    rect(slide,Inches(0.55),Inches(1.32),Inches(12.23),Pt(2.2),fill=LINE)
    _,tf2=tb(slide,Inches(11.6),Inches(0.45),Inches(1.18),Inches(0.6),MSO_ANCHOR.MIDDLE)
    para(tf2,f"{idx:02d} / 22",18,GRAY,align=PP_ALIGN.RIGHT,first=True,sb=0,sa=0)

def note(slide,text): slide.notes_slide.notes_text_frame.text=text

def bullets(slide,x,y,w,items,size=20,gap=12):
    _,tf=tb(slide,x,y,w,Inches(4.5)); first=True
    for it in items:
        if isinstance(it,tuple):
            head,body=it; p=para(tf,"",size,first=first,sb=gap,sa=gap)
            r=p.add_run(); r.text="• "; _font(r,size,ACCENT,True)
            r=p.add_run(); r.text=head; _font(r,size,NAVY,True)
            r=p.add_run(); r.text=body; _font(r,size,DARK)
        else:
            p=para(tf,"",size,first=first,sb=gap,sa=gap)
            r=p.add_run(); r.text="• "; _font(r,size,ACCENT,True)
            r=p.add_run(); r.text=it; _font(r,size,DARK)
        first=False

def fbox(slide,x,y,w,h,formula,sub=None,size=26):
    sp=rect(slide,x,y,w,h,fill=LIGHT,line=LINE); tf=sp.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
    r=p.add_run(); r.text=formula; _font(r,size,NAVY,True)
    if sub:
        p2=tf.add_paragraph(); p2.alignment=PP_ALIGN.CENTER
        r2=p2.add_run(); r2.text=sub; _font(r2,18,GRAY)

def table(slide,rows,x,y,w,col_w=None,row_h=Inches(0.85)):
    t=slide.shapes.add_table(len(rows),len(rows[0]),x,y,w,row_h*len(rows)).table
    if col_w:
        for i,cw in enumerate(col_w): t.columns[i].width=cw
    for r,row in enumerate(rows):
        for c,val in enumerate(row):
            cell=t.cell(r,c); cell.text=""; p=cell.text_frame.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
            run=p.add_run(); run.text=val; _font(run,19 if r else 20,WHITE if r==0 else DARK,bold=(r==0))
            cell.fill.solid(); cell.fill.fore_color.rgb=NAVY if r==0 else (LIGHT if r%2 else WHITE)
    return t

# 1 封面
s=prs.slides.add_slide(BLANK); rect(s,0,0,SW,SH,fill=NAVY); rect(s,0,Inches(5.9),SW,Inches(1.6),fill=BLUE)
rect(s,Inches(0.9),Inches(2.0),Inches(0.22),Inches(1.9),fill=ACCENT)
_,tf=tb(s,Inches(1.3),Inches(1.9),Inches(11),Inches(1.4)); para(tf,"第6章  电功率",44,WHITE,bold=True,first=True,sa=8)
_,tf=tb(s,Inches(1.32),Inches(3.3),Inches(11),Inches(1.0)); para(tf,"新教科版（2024）九年级物理上册 · 同步教学课件",24,LIGHT,first=True)
_,tf=tb(s,Inches(1.32),Inches(6.15),Inches(11),Inches(0.9)); para(tf,"电功 · 电功率 · 额定功率 · 焦耳定律 · 跨学科实践",20,WHITE,first=True)
note(s,"进入第6章《电功率》，先回忆电流、电压、电阻和欧姆定律，研究电流做功的快慢、多少与热效应。")

# 2 学习目标
s=prs.slides.add_slide(BLANK); hdr(s,"学习目标",2)
bullets(s,Inches(0.9),Inches(1.75),Inches(11.6),[
 ("理解电功：","知道电流做功实质，掌握 W = UIt 及单位。"),
 ("认识电功率：","理解做功快慢，掌握 P = W/t = UI 及推导式。"),
 ("额定与实际：","区分额定/实际电压功率，亮度由实际功率决定。"),
 ("测量与实验：","会用伏安法测量小灯泡电功率。"),
 ("焦耳定律：","掌握 Q = I²Rt 及电热应用。")],size=21,gap=14)
note(s,"前两条是概念公式基础；第三条是难点；第四条对应分组实验；第五条讲电热规律。")

# 3 导航
s=prs.slides.add_slide(BLANK); hdr(s,"本章内容导航",3)
ch=[("1","电  功","电流做功与电能表"),("2","电功率","做功快慢 · 公式 · 额定功率"),("3","焦耳定律","热效应与电热计算"),("4","跨学科实践","半导体与光伏发电")]
for i,(num,name,desc) in enumerate(ch):
    x=Inches(0.9)+Inches(3.05)*i; rect(s,x,Inches(2.3),Inches(2.75),Inches(2.6),fill=LIGHT,line=LINE)
    b=rect(s,x+Inches(0.25),Inches(2.6),Inches(0.8),Inches(0.8),fill=NAVY,shape=MSO_SHAPE.OVAL)
    b.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER; r=b.text_frame.paragraphs[0].add_run(); r.text=num; _font(r,26,WHITE,True)
    _,tf=tb(s,x+Inches(0.2),Inches(3.6),Inches(2.35),Inches(1.1))
    para(tf,name,24,NAVY,bold=True,first=True,align=PP_ALIGN.CENTER,sa=6); para(tf,desc,18,GRAY,align=PP_ALIGN.CENTER,sb=0)
note(s,"对照教材目录展开：电功、电功率（含额定功率）、焦耳定律、跨学科实践。")

# 4 情境
s=prs.slides.add_slide(BLANK); hdr(s,"生活情境：电流在为我们做功",4)
bullets(s,Inches(0.9),Inches(1.8),Inches(11.6),[
 "电流通过电灯，电能转化为光能和内能。","电流通过电动机，电能转化为机械能。","电流通过电热器，电能转化为内能。"],size=21,gap=14)
fbox(s,Inches(2.6),Inches(4.6),Inches(8.1),Inches(1.4),"电能转化为其他形式能的过程，就是电流做功的过程","消耗了多少电能，电流就做了多少功",22)
note(s,"从电灯、风扇、电热水壶切入，引出电功概念。")

# 5 电功
s=prs.slides.add_slide(BLANK); hdr(s,"一、电  功",5)
bullets(s,Inches(0.9),Inches(1.7),Inches(11.6),[
 ("定义：","电流所做的功叫电功，用 W 表示。"),("实质：","电能转化为其他形式能的过程。"),
 ("影响因素：","与电压 U、电流 I、通电时间 t 有关。")],size=21,gap=12)
fbox(s,Inches(1.6),Inches(3.9),Inches(4.6),Inches(1.7),"W = U I t","电功 = 电压 × 电流 × 时间",30)
fbox(s,Inches(7.1),Inches(3.9),Inches(4.6),Inches(1.7),"1 J = 1 V·A·s","单位 J；常用 kW·h（度）",22)
note(s,"三量对应同一段电路；1 kW·h = 3.6×10⁶ J；纯电阻 W=I²Rt=U²t/R。")

# 6 电能表
s=prs.slides.add_slide(BLANK); hdr(s,"电能表：测量消耗电能的仪表",6)
bullets(s,Inches(0.9),Inches(1.7),Inches(6.0),[
 ("作用：","测量一段时间内消耗的电能。"),("读数：","两次示数之差即用电量。"),
 ("参数：","220 V；10(20) A。"),("转盘：","3000 r/(kW·h)，每度电转 3000 转。")],size=19,gap=12)
rect(s,Inches(7.4),Inches(1.9),Inches(4.9),Inches(3.6),fill=LIGHT,line=LINE)
_,tf=tb(s,Inches(7.7),Inches(2.2),Inches(4.3),Inches(0.6)); para(tf,"电能表示数（kW·h）",18,NAVY,bold=True,first=True)
for i,d in enumerate(["0","2","3","5","8"]):
    box=rect(s,Inches(7.75)+Inches(0.78)*i,Inches(3.1),Inches(0.68),Inches(1.1),fill=WHITE,line=LINE)
    box.text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER; r=box.text_frame.paragraphs[0].add_run(); r.text=d; _font(r,30,NAVY)
_,tf=tb(s,Inches(7.7),Inches(4.5),Inches(4.3),Inches(0.8)); para(tf,"末位通常为小数位",18,GRAY,first=True)
note(s,"例：上月 0215.6，本月 0235.8，用电 20.2 度；末位是小数。")

# 7 电功率引入
s=prs.slides.add_slide(BLANK); hdr(s,"二、电功率：电流做功的快慢",7)
bullets(s,Inches(0.9),Inches(1.8),Inches(11.6),[
 "比较快慢：相同时间比做功多少；做相同功比时间长短。","电功率表示电流做功的快慢。"],size=21,gap=14)
fbox(s,Inches(2.4),Inches(3.6),Inches(8.5),Inches(1.6),"P = W / t","功率越大做功越快；越小越慢",26)
note(s,"类比机械功率；做功多少与快慢是两回事。")

# 8 公式单位
s=prs.slides.add_slide(BLANK); hdr(s,"电功率的公式与单位",8)
fbox(s,Inches(0.9),Inches(1.8),Inches(5.6),Inches(1.9),"P = W / t = U I","电功率 = 电压 × 电流",28)
fbox(s,Inches(6.9),Inches(1.8),Inches(5.6),Inches(1.9),"单位：瓦特（W）","1 kW=1000 W；1 W=1 J/s=1 V·A",24)
bullets(s,Inches(0.9),Inches(4.2),Inches(11.6),[
 ("推导式（纯电阻）：","P = I²R = U²/R。"),("注意：","UI 普适；含 R 推导式仅限纯电阻。")],size=20,gap=12)
note(s,"UI 是普适定义式；含 R 式仅电能全部转化为内能时使用。")

# 9 常见功率
s=prs.slides.add_slide(BLANK); hdr(s,"认识身边的电功率",9)
table(s,[["用电器","额定功率（约）","用电器","额定功率（约）"],["液晶电视机","100 W 左右","家用电冰箱","100 W 左右"],["台式电脑","200—300 W","电热水壶","1000—1500 W"],["LED 灯","10—40 W","空调（1 匹）","约 800—1000 W"]],Inches(0.9),Inches(1.9),Inches(11.5),[Inches(3.0),Inches(2.7),Inches(3.0),Inches(2.8)])
note(s,"建立数量级认识，实际以铭牌为准。")

# 10 例题1
s=prs.slides.add_slide(BLANK); hdr(s,"例题 1：求电功率与消耗的电能",10)
_,tf=tb(s,Inches(0.9),Inches(1.7),Inches(11.6),Inches(1.6))
para(tf,"例：220 V 电路中灯丝电流 0.18 A，正常工作 10 min。",21,DARK,first=True,sa=8)
para(tf,"求：（1）电功率；（2）消耗的电能。",21,DARK)
bullets(s,Inches(0.9),Inches(3.5),Inches(11.6),[
 ("已知：","U=220 V，I=0.18 A，t=600 s。"),("（1）","P=UI=220×0.18=39.6 W。"),
 ("（2）","W=Pt=39.6×600=2.376×10⁴ J。")],size=20,gap=12)
note(s,"规范解题：先统一单位，再选公式代入。")

# 11 额定
s=prs.slides.add_slide(BLANK); hdr(s,"三、额定电压与额定功率",11)
bullets(s,Inches(0.9),Inches(1.7),Inches(11.6),[
 ("额定电压 U额：","正常工作时的电压。"),("额定功率 P额：","额定电压下的功率。"),
 ("铭牌：","如 PZ220—40，即 220 V、40 W。"),("实际功率 P实：","实际电压下工作的功率。")],size=20,gap=12)
fbox(s,Inches(2.6),Inches(4.7),Inches(8.1),Inches(1.3),"U实 = U额 → P实 = P额，正常工作",size=22)
note(s,"额定值固定唯一；实际值随电压变化。")

# 12 实际功率
s=prs.slides.add_slide(BLANK); hdr(s,"实际电压变化时，功率怎样变",12)
table(s,[["电压关系","功率关系","工作状态"],["U实 < U额","P实 < P额","偏暗，不能正常工作"],["U实 = U额","P实 = P额","正常工作，性能最佳"],["U实 > U额","P实 > P额","过亮（烫），易烧坏"]],Inches(0.9),Inches(1.9),Inches(11.5),[Inches(3.0),Inches(3.0),Inches(5.5)])
_,tf=tb(s,Inches(0.9),Inches(5.5),Inches(11.6),Inches(1.0)); para(tf,"灯泡亮度由实际功率决定：实际功率越大越亮。",20,ACCENT,bold=True,first=True)
note(s,"亮暗看实际功率，不看额定功率。")

# 13 例题2
s=prs.slides.add_slide(BLANK); hdr(s,"例题 2：额定功率与实际功率",13)
_,tf=tb(s,Inches(0.9),Inches(1.7),Inches(11.6),Inches(1.8))
para(tf,"例：“220 V 100 W”灯泡（电阻不变）。",21,DARK,first=True,sa=8)
para(tf,"（1）正常发光电流与电阻；（2）接 110 V 时实际功率。",21,DARK)
bullets(s,Inches(0.9),Inches(3.7),Inches(11.6),[
 ("（1）","I额=100/220≈0.45 A；R=220²/100=484 Ω。"),("（2）","P实=110²/484=25 W。"),
 ("结论：","电压减半、电阻不变，功率变为 1/4。")],size=19,gap=12)
note(s,"先求电阻作为不变量，再代入实际电压。")

# 14 实验原理
s=prs.slides.add_slide(BLANK); hdr(s,"学生实验：测量小灯泡的电功率",14)
bullets(s,Inches(0.9),Inches(1.7),Inches(11.6),[
 ("原理：","P = UI，电压表测电压、电流表测电流。"),("器材：","电源、开关、滑动变阻器、电流表、电压表、灯泡、导线。"),
 ("连接：","灯泡与变阻器串联；电压表并在灯泡两端，电流表串联。"),("三次测量：","低于、等于、约 1.2 倍额定电压下测功率并观察亮度。")],size=19,gap=11)
note(s,"变阻器保护电路、改变灯泡电压；接线时开关断开、滑片置最大端。")

# 15 步骤记录
s=prs.slides.add_slide(BLANK); hdr(s,"实验步骤与数据记录",15)
steps=["按电路图连接，滑片置最大端，检查后闭合开关。","调至 U额，记录电流 I 与亮度。","调至低于 U额（如 0.8 U额），记录数据。","调至约 1.2 U额，记录后尽快断开开关。"]
bullets(s,Inches(0.9),Inches(1.65),Inches(11.6),[f"步骤 {i+1}：{st}" for i,st in enumerate(steps)],size=19,gap=10)
table(s,[["次数","电压 U/V","电流 I/A","电功率 P/W","亮度"],["1","","","","正常发光"],["2","","","","偏暗"],["3","","","","偏亮"]],Inches(1.6),Inches(4.5),Inches(10.1),[Inches(1.6),Inches(2.1),Inches(2.1),Inches(2.1),Inches(2.2)])
note(s,"数据现场填写；不同电压功率不同，不能求平均。")

# 16 热效应
s=prs.slides.add_slide(BLANK); hdr(s,"四、电流的热效应",16)
bullets(s,Inches(0.9),Inches(1.8),Inches(11.6),[
 "电流通过导体电能转化为内能，即电流热效应。","实例：电热水壶、电炉、电饭锅、电熨斗。","电热与电流、电阻、通电时间有关。"],size=21,gap=14)
fbox(s,Inches(2.6),Inches(4.6),Inches(8.1),Inches(1.3),"探究方法：控制变量法 + 转换法",size=19)
note(s,"猜想因素后用控制变量研究，热量用温度计或液面高度差转换显示。")

# 17 焦耳定律
s=prs.slides.add_slide(BLANK); hdr(s,"焦耳定律",17)
fbox(s,Inches(1.6),Inches(1.9),Inches(10.1),Inches(1.9),"Q = I² R t","热量 = 电流² × 电阻 × 通电时间",30)
bullets(s,Inches(0.9),Inches(4.2),Inches(11.6),[
 ("内容：","热量与电流二次方、电阻、通电时间成正比。"),("单位：","Q/J、I/A、R/Ω、t/s。"),
 ("纯电阻：","Q = W = UIt = U²t/R。")],size=19,gap=11)
note(s,"电流是平方项影响最显著；电动机等非纯电阻 W>Q，电热只能用 I²Rt。")

# 18 利用防止
s=prs.slides.add_slide(BLANK); hdr(s,"电热的利用与防止",18)
rect(s,Inches(0.9),Inches(1.8),Inches(5.55),Inches(4.2),fill=LIGHT,line=LINE)
_,tf=tb(s,Inches(1.2),Inches(2.1),Inches(5.0),Inches(0.7)); para(tf,"利用电热",24,NAVY,bold=True,first=True)
bullets(s,Inches(1.2),Inches(2.9),Inches(5.0),["电热器：电饭锅、电水壶、电熨斗、烤箱。","发热体：电阻率大、熔点高的镍铬合金。","保险丝：电流过大发热熔断保护电路。"],size=19,gap=12)
rect(s,Inches(6.85),Inches(1.8),Inches(5.55),Inches(4.2),fill=WHITE,line=LINE)
_,tf=tb(s,Inches(7.15),Inches(2.1),Inches(5.0),Inches(0.7)); para(tf,"防止电热危害",24,ACCENT,bold=True,first=True)
bullets(s,Inches(7.15),Inches(2.9),Inches(5.0),["电脑电视靠散热孔、片、风扇通风。","导线老化、接触不良及时检修。","防止电热引发火灾，注意用电安全。"],size=19,gap=12)
note(s,"辩证看待电热：利用加热，同时注意散热与安全。")

# 19 例题3
s=prs.slides.add_slide(BLANK); hdr(s,"例题 3：焦耳定律计算",19)
_,tf=tb(s,Inches(0.9),Inches(1.7),Inches(11.6),Inches(1.8))
para(tf,"例：44 Ω 电热器接 220 V，工作 5 min。",21,DARK,first=True,sa=8)
para(tf,"求：电流、产生热量和消耗电能。",21,DARK)
bullets(s,Inches(0.9),Inches(3.6),Inches(11.6),[
 ("电流：","I=U/R=220/44=5 A。"),("热量：","Q=I²Rt=5²×44×300=3.3×10⁵ J。"),
 ("电能：","纯电阻 W=Q=3.3×10⁵ J。")],size=19,gap=12)
note(s,"先求电流再求热量；5 min 换算 300 s；纯电阻 W=Q。")

# 20 跨学科
s=prs.slides.add_slide(BLANK); hdr(s,"跨学科实践：半导体与光伏发电",20)
bullets(s,Inches(0.9),Inches(1.8),Inches(11.6),[
 ("半导体：","介于导体与绝缘体之间，如硅、锗；用于二极管、集成电路、太阳能电池。"),
 ("光伏发电：","光生伏特效应把太阳能直接转化为电能，清洁可再生。"),
 ("能量转化：","太阳能→电能；可并网或存入蓄电池。"),
 ("联系本章：","输出有额定电压与功率，用电设备仍按电功、电功率、电热规律工作。")],size=19,gap=12)
note(s,"联系新能源与节能，光伏功率受光照强度、面积和角度影响。")

# 21 小结
s=prs.slides.add_slide(BLANK); hdr(s,"本章知识梳理",21)
blocks=[("电功 W",["W = UIt","J、kW·h","电能表测量"]),("电功率 P",["P=W/t=UI","P=I²R=U²/R","W、kW"]),("额定/实际",["额定值固定","实际功率随电压变","亮度由 P实 决定"]),("焦耳定律",["Q=I²Rt","纯电阻 Q=W","电热利用与防止"])]
for i,(head,lines) in enumerate(blocks):
    x=Inches(0.9)+Inches(3.05)*i; rect(s,x,Inches(1.9),Inches(2.75),Inches(3.9),fill=LIGHT,line=LINE)
    _,tf=tb(s,x+Inches(0.2),Inches(2.2),Inches(2.35),Inches(0.8)); para(tf,head,22,NAVY,bold=True,first=True,align=PP_ALIGN.CENTER)
    _,tf=tb(s,x+Inches(0.2),Inches(3.1),Inches(2.35),Inches(2.4))
    for j,ln in enumerate(lines): para(tf,"· "+ln,18,DARK,first=(j==0),sb=8,sa=8)
note(s,"电功讲多少、电功率讲快慢、额定实际讲状态、焦耳定律讲电热。")

# 22 练习
s=prs.slides.add_slide(BLANK); hdr(s,"课堂练习 · 课后思考",22)
bullets(s,Inches(0.9),Inches(1.7),Inches(11.6),[
 ("练习 1：","220 V 60 W 灯泡正常工作电流多大？（保留两位小数）"),
 ("练习 2：","灯丝断后搭上更亮，从电阻与实际功率解释。"),
 ("练习 3：","R₁=10 Ω、R₂=20 Ω 串联，相同时间谁发热多？"),
 ("课后任务：","观察三件家电铭牌，记录额定电压功率，估算日用电量。")],size=19,gap=12)
rect(s,Inches(0.9),Inches(5.5),Inches(11.5),Inches(1.0),fill=NAVY)
_,tf=tb(s,Inches(0.9),Inches(5.5),Inches(11.5),Inches(1.0),MSO_ANCHOR.MIDDLE)
para(tf,"谢谢大家 · 电功率源于生活，规律指导用电",22,WHITE,bold=True,align=PP_ALIGN.CENTER,first=True)
note(s,"练习1：I=60/220≈0.27 A。练习2：搭接后电阻变小，P=U²/R 变大。练习3：串联 I 相同，R₂ 大发热多。")

prs.save("新教科版九年级物理《电功率》课件22张.pptx")
print("slides:", len(prs.slides._sldIdLst))
