"""Read a marked text-PDF plus a line-per-beat recording Markdown file.

Supported PDF dialect: U+200B terminates each logical paragraph; display text
follows 【全文展示页】 up to the next 【环节：…】. Page/word selection stays in
the refs file. No font, geometry or replacement display text is accepted.
"""
from pathlib import Path
import argparse
import json
import re

from study_group import validate

CUE = re.compile(r'【([^】]+)】')
SECTION = re.compile(r'【环节(?:名称)?[：:]\s*([^】]+)】')
QUOTE = re.compile(r'《[^《》\r\n]+》')
WORD = re.compile(r'(?<!\S)([^\s：:]+)[：:]')
PINYIN_PAREN = re.compile(r'[（(][a-zA-Zāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü\s]+[）)]')
CLOSE = '”’」』）'
STOP = '，。；！？、：'


def need(test, message):
    if not test:
        raise ValueError(message)


def fields(obj, required, context, optional=()):
    need(isinstance(obj, dict) and set(required) <= obj.keys() <= set(required) | set(optional),
         f'{context} 仅接收来源选择：{", ".join(required)}'+('；可选 '+', '.join(optional) if optional else ''))


def one(seq, context):
    need(len(seq) == 1, f'{context}：需要恰好一处，实际 {len(seq)} 处')
    return seq[0]


def _pdf(path):
    try:
        import pymupdf
    except ImportError as exc:
        raise ValueError('读取带标记 PDF 需要 PyMuPDF：python -m pip install PyMuPDF') from exc
    out = []
    tables = []
    with pymupdf.open(str(path)) as doc:
        for page in doc:
            text = page.get_text()
            if not text.strip():
                raster = page.get_pixmap(matrix=pymupdf.Matrix(1,1), colorspace=pymupdf.csGRAY)
                need(min(raster.samples) >= 245, f'PDF 第 {page.number+1} 页有可见内容但没有文本层；请核对原稿')
                continue
            need('\u200b' in text and not text.split('\u200b')[-1].strip(),
                 f'PDF 第 {page.number+1} 页不符合 U+200B 段末标记格式，不能把 PDF 的版面折行当成原文分段')
            # A browser-exported logical paragraph may wrap over many PDF text
            # lines. Keep the source glyphs and their color, not the visual lines.
            fills=[(v['rect'], '#'+''.join(f'{round(c*255):02X}' for c in v['fill']))
                   for v in page.get_drawings() if v.get('fill') and len(v['fill'])==3
                   and min(v['fill'])<.95 and any(item[0]=='re' for item in v['items'])]
            glyphs=[(g['c'],g['bbox'],f'#{span["color"]:06X}') for block in page.get_text(
                'rawdict',flags=pymupdf.TEXTFLAGS_TEXT)['blocks'] for line in block.get('lines',[])
                for span in line['spans'] for g in span['chars']]
            raw=''.join(c for c,_,_ in glyphs)
            need(raw==text.replace('\r','').replace('\n',''),f'PDF 第 {page.number+1} 页的原字符与颜色层位置不一致；请看原件')
            page_rows = []
            offset=0
            for i, part in enumerate(raw.split('\u200b')[:-1],1):
                row=part.strip()
                start=offset+len(part)-len(part.lstrip());offset+=len(part)+1
                if not row:continue
                styles=[]
                xs0, ys0, xs1, ys1 = [], [], [], []
                for j, (ch,(x0,y0,x1,y1),ink) in enumerate(glyphs[start:start+len(row)]):
                    xs0.append(x0); ys0.append(y0); xs1.append(x1); ys1.append(y1)
                    mid=pymupdf.Point((x0+x1)/2,(y0+y1)/2)
                    bg=next((colour for rect,colour in reversed(fills) if mid in rect),None)
                    if styles and (ink,bg)==(styles[-1]['ink'],styles[-1]['fill']):
                        styles[-1]['end']+=1
                    else:
                        styles.append(dict(start=j,end=j+1,ink=ink,fill=bg))
                pid = f'p{page.number+1}.{i}'
                bbox = [round(min(xs0),1), round(min(ys0),1), round(max(xs1),1), round(max(ys1),1)] if xs0 else None
                rec = dict(id=pid, page=page.number+1, text=row, bbox=bbox, styles=styles,
                           cues=[dict(id=f'{pid}#c{j}',text=m[1]) for j,m in enumerate(CUE.finditer(row),1)])
                out.append(rec)
                page_rows.append(rec)
            # Also detect structured visual tables on this PDF page using U+200B logical cell texts
            try:
                found_tbls = page.find_tables()
                for t_obj in getattr(found_tbls, 'tables', []):
                    clean_rows = []
                    for r_cells in t_obj.cells:
                        pass
                    # Map each cell bbox in t_obj.rows to logical U+200B paragraphs whose center lies inside cell
                    for r_obj in t_obj.rows:
                        r_vals = []
                        for c_rect in r_obj.cells:
                            if c_rect is None:
                                r_vals.append('')
                                continue
                            cx0, cy0, cx1, cy1 = c_rect
                            matched = [
                                pr['text'] for pr in page_rows
                                if pr['bbox'] and cx0 - 3 <= (pr['bbox'][0] + pr['bbox'][2]) / 2 <= cx1 + 3
                                and cy0 - 3 <= (pr['bbox'][1] + pr['bbox'][3]) / 2 <= cy1 + 3
                            ]
                            r_vals.append(' '.join(matched).strip())
                        if any(r_vals):
                            clean_rows.append(r_vals)
                    if len(clean_rows) >= 2:
                        tables.append({'id': f'p{page.number+1}#tbl{len(tables)+1}', 'page': page.number + 1, 'rows': clean_rows})
            except Exception:
                pass
    need(out, 'PDF 没有可辨认的标记文本；不能使用扫描图或抽取空稿')
    return out, tables


def recording_lines(path):
    """One numbered, nonblank MD narration line per record; headings/attribution aren't spoken."""
    out=[]
    for i, row in enumerate(Path(path).read_text('utf-8-sig').splitlines(),1):
        text=row.strip()
        if not text or text.startswith('#') or re.fullmatch(r'>\s*[（(]注[：:].+[）)]',text):
            continue
        need(not text.startswith(('>','\x60\x60\x60','---','* ','- ')), f'录音稿第 {i} 行不是纯口播行，请确认用途')
        out.append(dict(id=f'r{len(out)+1:03d}', line=i, text=text))
    need(out, '录音稿没有口播')
    return out


def clauses(line):
    """Keep punctuation and closing quotes with the clause whose end they mark."""
    return re.findall(r'[^，。；！？、：]+(?:[，。；！？、：]+[”’」』）]*)?|[，。；！？、：]+[”’」』）]*',line)


def _read_cues(cue, text):
    h=re.fullmatch(r'(?:随台词)?(?:出)?(橘色虚线框|橙色虚线框|高亮条|高亮|刷色)[：:](.+)',text)
    if not h:return []
    mode='frame' if '虚线框' in h[1] else 'brush'
    if '旁出花字' not in h[2]:
        key=h[2].strip()
        if key.startswith('“') and key.endswith('”'):key=key[1:-1]
        return [dict(id=cue+'.s1',key=key,label=None,mode=mode)]
    out=[]
    for j,part in enumerate(h[2].split('；'),1):
        m=re.fullmatch('“(.+)”旁出花字“([^“”]+)”',part.strip())
        need(m,f'{cue}：框选范围或花字的引号格式不明确；请核对标记')
        out.append(dict(id=f'{cue}.s{j}',key=m[1],label=m[2],mode=mode))
    return out


def _definitions(cue, text):
    h=re.fullmatch(r'(?:右边|右侧)?释义板[：:]\s*(.*)',text)
    if not h:return []
    body=h[1];matches=list(WORD.finditer(body))
    if not matches or matches[0].start()!=0:return []
    out=[]
    for j,m in enumerate(matches):
        term=m[1];value=body[m.end():matches[j+1].start() if j+1<len(matches) else None].strip()
        if not value or any(q in term for q in '“”……') or '：' in value:
            return []  # not an ordinary word-definition list
        out.append(dict(id=f'{cue}.d{j+1}',term=term,text=term+'：'+value.rstrip('。')+'。'))
    return out


def _red(cue,text):
    m=re.fullmatch('标红[“「](.+?)[”」]',text)
    if not m:return []
    return [dict(id=f'{cue}.w{i}',text=w) for i,w in enumerate(m[1].split(),1)]


def _is_classical_body_row(r):
    t = r['text'].strip()
    if r['cues'] or not t:
        return False
    if any(k in t for k in ('逐字稿', '脚本', '范围：', '字词（', '分钟）')) or re.fullmatch(r'第[一二三四五六七八九十]+部分[：:]?', t):
        return False
    if re.fullmatch(r'[上中下][：:\s　].{1,16}', t) or (len(t) <= 18 and QUOTE.fullmatch(t)):
        return False
    return any(p in t for p in ('。', '，', '？', '！', '；'))


def catalog(pdf,recording):
    """Return true text paragraphs, cue/sub-item locators, tables and recording lines (JSON-safe)."""
    rows, tables = _pdf(Path(pdf))
    display=one([n for n,r in enumerate(rows) if any(c['text']=='全文展示页' for c in r['cues'])],'全文展示页标记')
    end=next((n for n in range(display+1,len(rows)) if SECTION.search(rows[n]['text'])),None)
    need(end is not None, '全文结束后没有独立的【环节：…】或【环节名称：…】标记，无法确定原段落范围')
    full=rows[display+1:end]
    if not full or any(r['cues'] for r in full):
        # Dialect B (e.g. L3 multi-part PDFs): classical text sits at the top of Page 1 before 【标题页】/【全文展示页】
        first_cue_idx = next((n for n, r in enumerate(rows[:display+1]) if r['cues']), display)
        full = [r for r in rows[:first_cue_idx] if _is_classical_body_row(r)]
    need(full and not any(r['cues'] for r in full),'全文段落缺失或含不可自动判定的指令')
    for r in rows:
        for c in r['cues']:
            c['events']=_read_cues(c['id'],c['text'])
            c['definitions']=_definitions(c['id'],c['text'])
            c['red']=_red(c['id'],c['text'])
    clean_paras = [PINYIN_PAREN.sub('', r['text']) for r in full]
    return dict(pdf=rows, tables=tables, recording=recording_lines(recording), paragraphs=clean_paras,
                raw_paragraphs=[r['text'] for r in full],
                display_ref=rows[display]['id'], fulltext_refs=[r['id'] for r in full])


class Index:
    def __init__(self,pdf,recording):
        self.data=catalog(pdf,recording)
        self.rows=self.data['pdf']
        self.pids={r['id']:n for n,r in enumerate(self.rows)}
        self.cues={c['id']:c for r in self.rows for c in r['cues']}
        self.record=self.data['recording'];self.last=None
    def row(self,key):
        need(isinstance(key,str) and key in self.pids,f'找不到 PDF 原段 {key!r}')
        return self.rows[self.pids[key]]
    def title(self,key):
        row=self.row(key);need(not row['cues'] and self.pids[key]<self.pids[self.data['display_ref']], '标题引用须取自全文展示前的篇目标题行')
        return one(QUOTE.findall(row['text']),'篇名')
    def notes(self, refs):
        need(isinstance(refs,list) and refs,'notes 须为按序的录音行引用数组')
        res=[]
        for ref in refs:
            m=re.fullmatch(r'r(\d{3,})(?:\[(\d*):(\d*)\])?',ref) if isinstance(ref,str) else None
            need(m and 1<=int(m[1])<=len(self.record),f'无效录音引用：{ref}')
            n=int(m[1]);t=self.record[n-1]['text'];a=int(m[2] or 0);b=int(m[3] or len(t))
            need(0<=a<b<=len(t), f'录音片段 {ref} 越界或为空')
            if self.last is not None:
                pn,pe=self.last
                need((n==pn and a==pe) or (n==pn+1 and pe==len(self.record[pn-1]['text']) and a==0),
                     f'{ref} 和上一个录音锚点不连续；不得跳句、重复或逆序')
            self.last=n,b;res.append(t[a:b])
        return '\r'.join(res)
    def focus(self,key):
        bits=re.split(r'……|…{1}|\.{3}',key)
        need(len(bits)<=2 and all(bits),'省略范围须提供唯一的起止原词')
        matches=[]
        for p in self.data['paragraphs']:
            for m in re.finditer(re.escape(bits[0]),p):
                if len(bits)==1:matches.append(m[0]);continue
                for tail in re.finditer(re.escape(bits[1]),p[m.end():]):
                    end=m.end()+tail.end()
                    while end<len(p) and p[end] in CLOSE:end+=1
                    matches.append(p[m.start():end])
        return {'text':one(matches,'稿定框选范围 '+key)}
    def check_spoken(self,blocks,text,context):
        raw=''.join(CUE.sub('',r['text']) for r in blocks)
        need(text.replace('\r','') in raw,context+'：录音锚点与 PDF 对应口播窗口不符；请核对稿本或调用范围')


def resolve_reading(pdf,recording,refs):
    fields(refs,('title','citation','section','display_notes','section_notes','states'),'通读来源计划')
    x=Index(pdf,recording);read=x.row(refs['section']);sec=SECTION.fullmatch(read['text'])
    need(sec and sec[1]=='古文通读','通读过渡须取【环节：古文通读】')
    j=x.pids[read['id']]+1;end=next((k for k in range(j,len(x.rows)) if SECTION.fullmatch(x.rows[k]['text'])),len(x.rows))
    block=x.rows[j:end]
    citationrow=x.row(refs['citation'])
    cite=re.search(r'(?:选自|出自)\s*(《[^《》]+》)',citationrow['text'])
    need(cite and ('选自' in citationrow['text'] or '出自' in citationrow['text']),'书籍出处须引自稿中明确写出的书名')
    display=x.notes(refs['display_notes']);section=x.notes(refs['section_notes'])
    x.check_spoken([x.row(x.data['display_ref'])],display,'首次全文')
    x.check_spoken(block[:1],section,'通读过渡')
    events={e['id']:e for row in block for c in row['cues'] for e in c['events']}
    for row in block:
        for c in row['cues']:
            need(c['events'],f'{c["id"]}：此通读画面标记不在固定组件范围，不能静默省略')
    states=[];seen=[]
    need(isinstance(refs['states'],list) and refs['states'],'至少一个通读状态')
    for s in refs['states']:
        fields(s,('cue','notes'),'通读状态')
        notes=x.notes(s['notes']);x.check_spoken(block,notes,'通读页')
        eid=s['cue']
        if eid is None:states.append(dict(notes=notes,focus=None,label=None,mode='none'));continue
        need(isinstance(eid,str) and eid in events,f'{eid} 不是本节范围内的框选/刷色来源')
        event=events[eid];seen.append(eid)
        states.append(dict(notes=notes,focus=x.focus(event['key']),label=event['label'],mode=event['mode']))
    need(seen==list(events),'通读状态须按原稿依次呈现全部已标记范围，不得重复或遗漏')
    return dict(title=x.title(refs['title']),citation='——选自'+cite[1],paragraphs=x.data['paragraphs'],display_notes=display,section_notes=section,states=states)


def resolve_study(pdf,recording,refs):
    fields(refs,('title','original','board','states'),'普通释词来源计划')
    x=Index(pdf,recording);row=x.row(refs['original']);text=row['text'];original_i=x.pids[row['id']]
    need(not row['cues'] and any(text in p for p in x.data['paragraphs']),'研读段须是稿中全文的原句')
    bid=refs['board'];need(isinstance(bid,str) and bid in x.cues,'词义板标记不存在')
    cp=bid.split('#')[0];board_i=x.pids[cp]
    preceding=[r for r in x.rows[:board_i] if not r['cues'] and r['text'] in ''.join(x.data['paragraphs'])]
    need(preceding and preceding[-1]['id']==row['id'] and board_i>original_i,'词义板不属于所选研读段')
    board=x.cues[bid];defs={k['id']:k for k in board['definitions']}
    need(defs,'当前标记不是可拆解的普通词义板；分类/句式等请按对应页型取用')
    group=x.rows[board_i]
    need(any(c['text']=='左右排版' for c in group['cues']),'不是显式【左右排版】词义页组')
    reds={k['id']:k['text'] for c in group['cues'] for k in c['red']}
    need(not any('标红' in c['text'] and not c['red'] for c in group['cues']), '标红语法无法完整解析，请核对原句')
    j=board_i+1;end=next((k for k in range(j,len(x.rows)) if x.rows[k]['cues'] or x.rows[k]['text'] in ''.join(x.data['paragraphs'])),len(x.rows))
    blocks=x.rows[j:end];chunks=clauses(text)
    need(''.join(chunks)==text,'原句标点格式不受支持，无法绑定分句')
    out=[];released=[];current_visible=[];seen_red=set()
    need(isinstance(refs['states'],list) and refs['states'],'至少一个释词状态')
    for state in refs['states']:
        fields(state,('notes','focus','red','reveal'),'普通释词状态',optional=('visible',))
        notes=x.notes(state['notes']);x.check_spoken(blocks,notes,'释词页')
        ff=state['focus'];need(isinstance(ff,list) and len(ff)==2 and all(type(k) is int for k in ff) and 1<=ff[0]<=ff[1]<=len(chunks),'focus 须为原句中的起止分句序号')
        span=''.join(chunks[ff[0]-1:ff[1]])
        def selector(word):
            need(text.count(word)==1,f'“{word}”在该研读原文不唯一，不能猜位置')
            return {'text':word}
        reveal=state['reveal'];need(isinstance(reveal,list),'reveal 须为新讲词义编号数组')
        positions=[]
        for did in reveal:
            need(isinstance(did,str) and did in defs and did not in released,'新揭晓释义必须引用当前词义板未展示的词')
            term=defs[did]['term'];needle='“'+term+'”'
            pos=notes.find(needle)
            need(pos>=0,f'{did}：本页口播尚未讲到带引号的词头「{term}」，不能提前展示')
            positions.append(pos);released.append(did)
        need(positions==sorted(positions),'同页新增释义的次序与口播不符')
        if 'visible' in state:
            vis=state['visible']
            need(isinstance(vis,list) and len(vis)==len(set(vis)) and all(isinstance(k,str) and k in released for k in vis),
                 'visible 须为不重复的已揭晓词义编号数组')
            need(all(did in vis for did in reveal),'visible 须包含本页新揭晓的词义编号')
            current_visible=list(vis)
        elif reveal:
            # 默认替换：新讲词条替换上一页词条；合讲或比较时用 visible 显式并列。
            current_visible=list(reveal)
        red=state['red'];need(isinstance(red,list) and len(red)==len(set(red)),'red 须为不重复标红编号数组')
        for rid in red:
            need(isinstance(rid,str) and rid in reds,'标红必须引用该段的稿定红字')
            need(reds[rid] in {defs[q]['term'] for q in released}, '标红的词尚未讲到')
        seen_red.update(red)
        out.append(dict(kind='definitions',source=bid+':'+','.join(state['notes']),notes=notes,
                        highlight=selector(span),red=[selector(reds[k]) for k in red],definitions=[defs[k]['text'] for k in current_visible]))
    need(set(released)==set(defs) and seen_red==set(reds),'本组未完整揭晓稿定词义或红字')
    return validate(dict(original=text,citation='——选自'+x.title(refs['title']),states=out))


def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('action',choices=('inspect','reading','study'));p.add_argument('pdf',type=Path);p.add_argument('recording',type=Path)
    p.add_argument('--refs',type=Path);p.add_argument('--output',type=Path);args=p.parse_args()
    if args.action=='inspect':result=catalog(args.pdf,args.recording)
    else:
        if args.refs is None:p.error('--refs 为必需')
        f=resolve_reading if args.action=='reading' else resolve_study
        result=f(args.pdf,args.recording,json.loads(args.refs.read_text('utf-8-sig')))
    data=json.dumps(result,indent=2,ensure_ascii=False)
    if args.output:
        args.output.parent.mkdir(parents=True,exist_ok=True);args.output.write_text(data+'\n','utf-8')
    else:print(data)
if __name__=='__main__':main()


