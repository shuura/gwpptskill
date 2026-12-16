"""Native L1 opening full-text / reading component. Public CLI accepts manuscript references only."""
import argparse
import json
import math
import shutil
import tempfile
from pathlib import Path
from uuid import uuid4
from native import by_id, next_state, page_from, put_notes, saved_copy
from study_group import (quiet_powerpoint, send_behind, MASTERS, MATERIAL, char_span, characters, fields, geometry,
                         locate, normalize, paste, require, set_geometry, string, words)
from course_review import check as check_placeholders

BODY, TITLE, CREDIT = '全文｜原文', '全文｜篇名', '全文｜出处'
DISPLAY_BG, READING_BG, BAMBOO, BANNER = '全文｜方框背景', '通读｜卷轴背景', '全文｜竹叶', '通读｜环节横幅'
LABEL, FRAME, BRUSH = '通读｜结构花字', '通读｜结构框｜', '通读｜刷条｜'
FACE, DARK, GRAY = '霞鹜文楷 GB', 0x4B4646, 0x7C7C7C
TOL = .75


def master(level):
    require(level == 'L1', '此固定组件当前支持 L1；其他级别请使用本级原生母版，不套 L1。')
    return MASTERS/'L1占位母版.pptx'


def validate(bound):
    fields(bound, ('title','citation','paragraphs','display_notes','section_notes','states'), '通读绑定结果')
    for key in ('title','citation'):
        string(bound[key],key)
    for key in ('display_notes','section_notes'):
        string(bound[key],key,empty=True,multiline=True)
    require(isinstance(bound['paragraphs'], list) and bound['paragraphs'], '全文缺原稿段落')
    for paragraph in bound['paragraphs']:
        string(paragraph,'每段原文须连续')
    require(isinstance(bound['states'],list) and bound['states'], '通读缺画面状态')
    full = '\r'.join(bound['paragraphs'])
    for st in bound['states']:
        fields(st, ('mode','focus','label','notes'), '通读状态')
        string(st['notes'],'备注',empty=True,multiline=True)
        require(st['mode'] in ('frame','brush','none'), '通读仅支持虚线框、浅橘刷条或无标注')
        if st['mode']=='none':
            require(st['focus'] is None and st['label'] is None, '无标注状态不得带选段或花字')
        else:
            locate(full,st['focus'],'通读选段')
            if st['label'] is not None:
                string(st['label'],'稿定结构花字')
    return full


def keep(slide, ids):
    for o in list(slide.Shapes):
        if o.Id not in ids:
            o.Delete()


def ink(sh):
    tr=sh.TextFrame2.TextRange
    return tr.BoundLeft,tr.BoundTop,tr.BoundLeft+tr.BoundWidth,tr.BoundTop+tr.BoundHeight


def overlap(a,b,margin=0):
    return min(a[2],b[2])+margin > max(a[0],b[0]) and min(a[3],b[3])+margin > max(a[1],b[1])


def text_slot(sh,value,sz,line,align=1,indent=0,color=DARK,after=0):
    tf=sh.TextFrame2
    tf.AutoSize,tf.WordWrap,tf.VerticalAnchor=0,-1,1
    tf.MarginLeft=tf.MarginRight=tf.MarginTop=tf.MarginBottom=0
    tr=tf.TextRange
    tr.Text=value
    font=tr.Font
    font.Name=font.NameFarEast=FACE
    font.Size,font.Spacing,font.Bold=sz,0,0
    font.Fill.ForeColor.RGB=color
    pf=tr.ParagraphFormat
    pf.Alignment,pf.FirstLineIndent,pf.LeftIndent,pf.RightIndent=align,indent,0,0
    pf.LineRuleWithin=pf.LineRuleBefore=pf.LineRuleAfter=0
    pf.SpaceWithin,pf.SpaceBefore,pf.SpaceAfter=line,0,after


def configure_display(s, bound, full):
    keep(s,{5,6,7,4})
    b,t=by_id(s,7),by_id(s,4)
    by_id(s,5).Name,by_id(s,6).Name=DISPLAY_BG,BAMBOO
    b.Name,t.Name=BODY,TITLE
    # Measure the unmarked reading area once. Never narrow it or insert a break to make a mark fit.
    set_geometry(b,114,151,732,293)
    for size in (27,26,25,24):
        text_slot(b,full,size,size*1.52,indent=size*2,after=7)
        h=ink(b)[3]-ink(b)[1]
        if h<=293:break
    else:
        raise ValueError('全文在 L1 单页可读字号下放不下；请按原规范确认节选/分页后走对应原生页。')
    b.Top=151+(293-h)/2
    set_geometry(t,180,b.Top-67,600,47)
    text_slot(t,bound['title'],33,42,align=2)
    require(ink(t)[3]-ink(t)[1] < 50, '篇名不适合单行标准布局；请用对应原生页')
    c=t.Duplicate().Item(1);c.Name=CREDIT
    set_geometry(c,117,445,730,31)
    text_slot(c,bound['citation'],18,26,align=3,color=GRAY)
    require(ink(c)[3]-ink(c)[1] < 32,'出处不适合标准单行页脚')
    put_notes(s,bound['display_notes'])


def char_boxes(body):
    """Layout index from native PowerPoint. Character indices stay Python-side until the COM call."""
    full=words(body); char=characters(body)
    size=body.TextFrame2.TextRange.Font.Size
    boxes=[]
    for i,c in enumerate(full):
        if c=='\r':
            boxes.append(None)
            continue
        g=char(*char_span(full,i,1))
        x,y=g.BoundLeft,g.BoundTop
        # BoundHeight of the final character can include paragraph space-after. It is not ink.
        boxes.append((x,y+size*.19,x+g.BoundWidth,y+size*1.44))
    return boxes


def lines_for(boxes):
    lines=[]
    for box in boxes:
        if box is None:continue
        x,y,rr,b=box
        if lines and abs(y-lines[-1][1])<1:
            lines[-1]=(min(lines[-1][0],x),y,max(lines[-1][2],rr),max(lines[-1][3],b))
        else:
            lines.append((x,y,rr,b))
    return lines


def marks(full, boxes, state):
    if state['mode']=='none':return []
    start,count=locate(full,state['focus'],'通读范围')
    lines=lines_for(boxes[start:start+count])
    if state['mode']=='frame':
        # A whole paragraph can share one outer frame only when its lines are comparably full.
        # A short trailing fragment remains tightly framed, not a full-width empty rectangle.
        left,right=min(l[0] for l in lines),max(l[2] for l in lines)
        if (len(lines)>1 and (start==0 or full[start-1]=='\r') and
            (start+count==len(full) or full[start+count]=='\r') and
            all((rr-x)/(right-left)>.76 for x,y,rr,b in lines)):
            lines=[(left,lines[0][1],right,lines[-1][3])]
        out=[]
        for x,y,rr,b in lines:
            # Do not include the next character when the selection ends in the middle of its line.
            tail=boxes[start+count] if start+count<len(boxes) else None
            side=0 if tail and abs(tail[1]-y)<1 and abs(tail[0]-rr)<1 else 3
            lead=boxes[start-1] if start else None
            pad=2 if lead and abs(lead[1]-y)<1 else 4
            out.append((x-pad,y,rr+side-x+pad,b-y))
        return out
    return [(x-1,(y+b-h)/2,rr-x+2,h) for x,y,rr,b in lines for h in [min(24,(b-y)*.80)]]


def label_at(label,state,rects,blocked):
    """Find a nearby free patch of paper, never move the text, shrink the type or cover another line."""
    label.TextFrame.TextRange.Text=state['label']
    label.Name=LABEL
    sz=label.TextFrame2.TextRange.Font.Size
    label.Width=max(label.Width,sz*(len(state['label'])+.55))
    label.TextFrame2.WordWrap=0
    l,t,r,b=ink(label)
    ox,oy=l-label.Left,t-label.Top
    w,h=r-l,b-t
    rects=[(x,y,x+ww,y+hh) for x,y,ww,hh in rects]
    first,last=rects[0],rects[-1]
    top,bottom=first[1],last[3]
    left,right=min(v[0] for v in rects),max(v[2] for v in rects)
    # Prioritise above the first line, then beside/under the last, as in the native reading master.
    poses=[(first[0],top-h-7),(right-w,top-h-7),(last[2]+14,(last[1]+last[3]-h)/2),
           (left,bottom+8),(right-w,bottom+8),(first[0]-w-12,first[1])]
    xs=[left, right-w, (left+right-w)/2, last[2]+14]
    ys=[top-h-7,bottom+8, (last[1]+last[3]-h)/2]
    xs += [v for box in blocked+rects for v in (box[0]-w-4,box[2]+4)]
    ys += [v for box in blocked+rects for v in (box[1]-h-3,box[3]+3)]
    candidates=poses+sorted(((x,y) for x in xs for y in ys),
                             key=lambda p:min(math.hypot(p[0]-x,p[1]-y) for x,y in poses))
    for x,y in candidates:
        bb=(x,y,x+w,y+h)
        if x<78 or y<75 or x+w>884 or y+h>476:continue
        if any(overlap(bb,o,2) for o in blocked+rects):continue
        if min(math.hypot(max(o[0]-bb[2],bb[0]-o[2],0),max(o[1]-bb[3],bb[1]-o[3],0)) for o in rects)>42:
            continue
        label.Left,label.Top=x-ox,y-oy
        return
    raise ValueError('结构花字在原句附近放不下：'+state['label']+'。保留本级字号，另选原生页型实图确认。')


def note(s):
    return next(o.TextFrame.TextRange.Text for o in s.NotesPage.Shapes
                if o.Type==14 and o.PlaceholderFormat.Type==2)


def append_reading(deck,material,bound,level='L1'):
    """Append full-text display, its reading section divider, then reading states. Return first slide index."""
    m=master(level);full=validate(bound);first=deck.Slides.Count+1
    require(abs(deck.PageSetup.SlideWidth-960)<TOL and abs(deck.PageSetup.SlideHeight-540)<TOL,
            '固定组件要求 960×540 pt 的本级母版副本')
    display=page_from(deck,m,2)
    configure_display(display,bound,full)
    section=page_from(deck,m,3)
    keep(section,{4,9});put_notes(section,bound['section_notes'])
    seed=page_from(deck,m,4)
    keep(seed,{9,6,13,20})
    for id_,name in ((9,READING_BG),(6,BAMBOO),(13,BANNER),(20,LABEL)):
        by_id(seed,id_).Name=name
    for name in (BODY,TITLE,CREDIT):
        source=display.Shapes.Item(name)
        target=paste(seed,source)
        require(words(target)==words(source), '复制原文对象失败；请勿在制作过程中使用系统剪贴板')
        target.Name=name
        set_geometry(target,*geometry(source))
    boxes=char_boxes(seed.Shapes.Item(BODY))
    blocked=lines_for(boxes)+[ink(seed.Shapes.Item(TITLE)),ink(seed.Shapes.Item(CREDIT))]
    for state in bound['states']:
        s=next_state(seed);s.MoveTo(deck.Slides.Count)
        rects=marks(full,boxes,state)
        for n,bounds in enumerate(rects,1):
            isframe=state['mode']=='frame'
            p,id_=(5,11) if isframe else (2,40)
            o=paste(s,by_id(material.Slides.Item(p),id_))
            if isframe:o.Fill.Visible=0
            o.Name=(FRAME if isframe else BRUSH)+str(n)
            set_geometry(o,*bounds)
            send_behind(s, o, s.Shapes.Item(BODY))
        lab=s.Shapes.Item(LABEL)
        if state['label'] is None:lab.Delete()
        else:label_at(lab,state,rects,blocked)
        put_notes(s,state['notes'])
    seed.Delete()
    return first


def label_style(sh):
    r=sh.TextFrame2.TextRange.Font
    return (r.NameFarEast,r.Size,r.Fill.ForeColor.RGB,sh.ThreeD.Depth)


def close_geom(a,b):return all(abs(x-y)<TOL for x,y in zip(a,b))


def verify_reading(deck,bound,first=1,level='L1'):
    """Verify saved native shapes and measured selection geometry against resolved source references."""
    m=master(level);full=validate(bound);states=bound['states']
    require(1<=first and first+len(states)+1<=deck.Slides.Count,'成品页数不足')
    with saved_copy(deck.Application,m) as (source,_):
        expected_style=label_style(by_id(source.Slides.Item(4),20))
    baseline=None
    for offset,state in enumerate([None]+states):
        i=first if offset==0 else first+offset+1
        s=deck.Slides.Item(i); where=f'第 {i} 页'
        obj={sh.Name:sh for sh in s.Shapes}
        require(len(obj)==s.Shapes.Count,where+'：对象重名')
        fixed={BODY,TITLE,CREDIT,BAMBOO}|({DISPLAY_BG} if state is None else {READING_BG,BANNER})
        require(fixed<=obj.keys(),where+'：缺少全文固定对象')
        body=obj[BODY]
        require(words(body)==full and words(obj[TITLE])==bound['title'] and words(obj[CREDIT])==bound['citation'],
                where+'：原文段落、篇名或出处与原稿不符（不允许人工软换行）')
        require(note(s)==normalize(bound['display_notes'] if state is None else state['notes']),where+'：备注与录音稿不符')
        pf=body.TextFrame2.TextRange.ParagraphFormat
        require(pf.Alignment==1 and abs(pf.FirstLineIndent-2*body.TextFrame2.TextRange.Font.Size)<TOL,
                where+'：原文必须左对齐、段首原生缩进两字')
        for name in (BODY,TITLE,CREDIT):
            require(obj[name].Visible and obj[name].TextFrame2.TextRange.Font.NameFarEast==FACE,
                    where+'：正文/篇名/出处未显示或字体被替换')
        cr=obj[CREDIT].TextFrame2.TextRange.Font
        require(cr.Size<body.TextFrame2.TextRange.Font.Size and cr.Fill.ForeColor.RGB==GRAY,
                where+'：书籍出处应灰色且小于正文')
        boxes=char_boxes(body)
        lock=[*geometry(body),*geometry(obj[TITLE]),*geometry(obj[CREDIT]),
              *[v for line in lines_for(boxes) for v in line]]
        if baseline is None:baseline=lock
        require(len(baseline)==len(lock) and close_geom(baseline,lock),where+'：正文位置、换行或字行发生变化')
        if state is None:
            require(set(obj)==fixed,where+'：无标注全文页出现意外对象')
            continue
        mark=FRAME if state['mode']=='frame' else BRUSH
        rects=marks(full,boxes,state)
        for k,rect in enumerate(rects,1):
            key=mark+str(k);fixed.add(key)
            require(key in obj and obj[key].Visible and close_geom(geometry(obj[key]),rect) and obj[key].ZOrderPosition<body.ZOrderPosition,
                    where+'：框/刷条范围或层次错误 '+key)
        if state['label'] is not None:
            fixed.add(LABEL)
            require(LABEL in obj and obj[LABEL].Visible and words(obj[LABEL])==state['label'] and
                    label_style(obj[LABEL])==expected_style,where+'：结构花字应保留本级母版字号、字体与字效')
            lb=ink(obj[LABEL]); obstacles=lines_for(boxes)+[ink(obj[TITLE]),ink(obj[CREDIT])]
            require(not any(overlap(lb,box) for box in obstacles),where+'：花字遮住原文、篇名或出处')
            require(lb[0]>=78-TOL and lb[1]>=75-TOL and lb[2]<=884+TOL and lb[3]<=476+TOL,
                    where+'：结构花字越出阅读区')
            require(min(math.hypot(max(x-lb[2],lb[0]-x-w,0),max(y-lb[3],lb[1]-y-h,0))
                        for x,y,w,h in rects)<=42+TOL,where+'：结构花字已脱离当前选段')
        require(set(obj)==fixed,where+'：额外/遗漏标注或样例对象')
    section=deck.Slides.Item(first+1)
    require(note(section)==normalize(bound['section_notes']),f'第 {first+1} 页：通读环节备注错误')
    require(any(o.HasTextFrame and words(o)=='古文通读' for sh in section.Shapes if sh.Type==6 for o in sh.GroupItems),
            f'第 {first+1} 页：通读环节标题错误')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('mode',choices=('proof','produce','audit'))
    p.add_argument('refs',type=Path);p.add_argument('pptx',type=Path)
    p.add_argument('--source',type=Path,required=True);p.add_argument('--recording',type=Path,required=True)
    p.add_argument('--level',default='L1');p.add_argument('--first',type=int,default=1)
    a=p.parse_args();m=master(a.level)
    from lesson_source import resolve_reading
    bound=resolve_reading(a.source,a.recording,json.loads(a.refs.read_text('utf-8-sig')))
    with quiet_powerpoint() as app:
        _run_reading(app, a, m, bound)


def _run_reading(app, a, m, bound):
    path = a.pptx.resolve()
    def audit(file,first):
        with saved_copy(app,file) as (deck,snapshot):
            check_placeholders(snapshot)
            verify_reading(deck,bound,first,a.level)
    if a.mode=='audit':
        audit(path,a.first)
    else:
        proof = a.mode=='proof'
        require(not path.exists() and (proof or path.suffix.lower()=='.pptx'),
                '请指定新的预览目录（proof）或未存在的 .pptx（produce）')
        if proof:
            hardest=max(bound['states'],key=lambda st:(len(st['label'] or ''),len((st['focus'] or {}).get('text',''))))
            bound=dict(bound,states=[hardest])
        path.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.TemporaryDirectory(dir=path.parent,prefix='reading-') as work:
            scratch=Path(work)/(uuid4().hex+'.pptx')
            shutil.copyfile(m,scratch)
            deck=app.Presentations.Open(str(scratch),0,0,0)
            try:
                with saved_copy(app,MATERIAL) as (lib,_):
                    first=append_reading(deck,lib,bound,a.level)
                for i in range(first-1,0,-1):deck.Slides.Item(i).Delete()
                deck.Save()
            finally:
                deck.Saved=True;deck.Close()
            audit(scratch,1)
            if proof:
                output=Path(work)/'预览';output.mkdir()
                with saved_copy(app,scratch) as (d,_):
                    for i,name in ((1,'01-无框全文'),(3,'02-通读关键状态')):
                        d.Slides.Item(i).Export(str(output/(name+'.png')),'PNG',1280,720)
                output.rename(path)
                print('已导出无框全文和最长花字（无花字时取最长选段），请与本级母版实图比较：'+str(path))
                return
            scratch.replace(path)
    print(f'{len(bound["states"])+2} 页全文/通读组件通过检查：{path}')

if __name__=='__main__': main()


