"""Inspect the saved PPTX. Production components may not attest to their own output."""
from collections import Counter, defaultdict
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import json
import posixpath
import re

from lesson_policy import citation_matches_title, default_lesson_citation
from study_group import find_ascii_punctuation_errors

ROOT = Path(__file__).resolve().parents[1]
DOCS = {
    '排版规范': 'archive/小古文PPT制作排版参考及规范/小古文PPT制作排版参考及规范.md',
    '重要问题': 'archive/重要问题.txt',
    '用户裁定': 'references/现行制作规范.md',
}
# Anchors are excerpts, not substitutes for the originals. Line numbers are located at run time.
BASIS = {
    '原文可编辑': ('排版规范', '原文是文字，不是图片'),
    '原句来源': ('用户裁定', '逐字稿决定教学内容'),
    '页组溯源': ('排版规范', '展示顺序必须和台词讲解顺序一致'),
    '录音与画面': ('用户裁定', '画面出什么、何时揭晓'),
    '花字用途': ('排版规范', '不用于正文、原文、释义'),
    '原文自然折行': ('用户裁定', '原文块在板内摆正、自然换行'),
    '全文自然折行': ('用户裁定', '其余文字按框宽自然换行'),
    '原文分段': ('重要问题', '全文的分段按照考点全解的分段'),
    '原文左对齐和缩进': ('排版规范', '但每一行文字左对齐，每段开头空两个字符'),
    '全文连续状态': ('排版规范', '排版与第一个全文页完全一致'),
    '结构花字': ('重要问题', '所有用于划分文章结构的内容统一使用指定黄色花字'),
    '结构花字母版': ('用户裁定', '保留原字号和字效'),
    '刷色层次': ('排版规范', '高亮条都在文字下一层'),
    '词义板头': ('重要问题', '标签层级要区分'),
    '固定板头': ('用户裁定', '研读板头固定“词义解释”'),
    '词条句号': ('重要问题', '字词解释都要加句点'),
    '词义字体': ('用户裁定', '词头和释义）统一使用江城圆体 500W'),
    '释义次序': ('重要问题', '先说哪个先出哪个'),
    '通假字': ('排版规范', '要写“同X”不写“通X”'),
    '备注口播': ('排版规范', '每页备注（演讲者备注）完全复制逐字稿对应内容'),
    '总结正文': ('排版规范', '文言知识按类分组罗列'),
    '唯一总结': ('用户裁定', '仅一页总结正文'),
    '页序': ('排版规范', '实际页数以逐字稿为准'),
    '固定过渡': ('排版规范', '背景、横幅、装饰、标题样式全部固定'),
    '编辑态占位': ('用户裁定', '编辑态默认标题或内容框必须修正'),
    '原文留白': ('重要问题', '标题、作者和正文留距离'),
    '研读板面': ('重要问题', '如果用各种板子，每一个都不要太大'),
    '标点': ('重要问题', '整体标点符号都要中文'),
    '译文版式': ('重要问题', '翻译句子的都不要突然居中排句子'),
    '全屏选段': ('排版规范', '整段文字全屏居上'),
    '第三环节': ('排版规范', '环节页标题和左上标签名随脚本改'),
    '原生素材': ('排版规范', '素材优先从样稿PPT和模板素材PPT里调用'),
    '知识类别': ('重要问题', '每一个类型的文言知识都有固定格式'),
    '按人物区分': ('重要问题', '一个人固定一个颜色'),
    '道理板': ('重要问题', '道理如果遮挡原文'),
    '篇名书名号': ('用户裁定', '全文页标题统统不加书名号'),
    '研读出处': ('用户裁定', '出处固定写篇名「——选自《篇名》」'),
}
# Pending visual/source work follows the actual page inventory. The machine never signs it off.
MANUAL = {
    '全课': [('页序','按稿核对固定环节、全文分段依据、分合与出示时机；课后练习不默认入课。'),
            ('标点','核对中文标点；口播读音留备注，不执行旧的预加拼音规定。'),
            ('原生素材','对照原生底页和组件：字号、装饰比例、字形、文字与板边距离。'),
            ('花字用途','按实际用途逐个核对花字：释义、知识正文不用花字；结构提示和其他短提示用不同款式，不盖原句。'),
            ('备注口播','逐页按稿查备注起止、停顿、内容与画面时机；全课文本串对上不能证明逐页时机对。')],
    '环节':[('固定过渡','与本级过渡页实图对照；只按稿更换环节名。')],
    '全文':[('原文分段','先对本课《考点全解》分段；未给时依篇章。分屏或节录要有稿件/规范依据。'),
            ('原文留白','看阅读区是否整体居中；篇名、作者、正文和页脚出处各自留白。')],
    '通读':[('结构花字','最长花字与无框全文、同级母版并排：原文不跳行，结构提示醒目、贴近原句且不遮字。'),
            ('刷色层次','框/条与当前原句逐行对齐。'),
            ('按人物区分','多人长文核对全篇：人物与颜色固定对应，包括没有翻页的画面。')],
    '释词':[('研读板面','左板居中、段内左对齐，出处在右下；右栏首行及标签内上下留白以实际字形为准。'),
            ('释义次序','逐条对照稿件、备注及连续实图：讲哪词才出哪词，切换焦点不残留旧知识。'),
            ('知识类别','古今义共词头、古今对齐；通假、活用、多义分组依原规范。以当前裁定使用「词义解释」板头，类别置相应词条下；强调读音时在词头后用中文括号行内注音如 衣（yì）：穿。（澳声通拼音文楷Medium，e/ē/é/ě/è 切澳声通拼音鼎楷-简）。'),
            ('刷色层次','标红应指向当时讲的字，刷条至少覆盖所在分句；跨行刷条跟随实际字行。')],
    '其他研读':[('全屏选段','宽板/分栏是否服务当前译句、追问或朗读；不为未来内容空出半屏。'),
                ('译文版式','译文按稿出，紧接释词时核对同屏关系、对应原句和内边距。')],
    '第三环节':[('第三环节','内容页与稿定标题相符；保留推理所需原文，不提前露结论。'),
               ('道理板','使用人物/道理板时，检查正文与原文关系、对齐和留白。')],
    '总结':[('总结正文','对照研读实页逐项回收；看橙色栏目、分隔线、分类格式及上下栏实际起笔和续行。'),
            ('知识类别','同类古今义统一给全或只列词头；通假字的本字用双引号，释义与本字同放括号内。')],
    '其他':[('页序','核认本页用途并逐项查两份原件；未识别的对象或页型不算已检。')],
}

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

_PINYIN_PAREN_RE = re.compile(r'[（(][a-zA-Zāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü\s]+[）)]')
_QUOTE_EQUIV_TABLE = str.maketrans({'“': '"', '”': '"', '‘': "'", '’': "'"})


def normalize_spoken_for_compare(text):
    """Flatten spoken text (stripping whitespace/pinyin parens) and normalize CJK/ASCII quotes."""
    s = _PINYIN_PAREN_RE.sub('', str(text or ''))
    s = s.replace('\r', '').replace('\n', '').replace('\v', '').replace('\u200b', '').replace(' ', '')
    return s.translate(_QUOTE_EQUIV_TABLE)

def standard_files():
    return {k: ROOT/f for k,f in DOCS.items()}

def rules():
    files=standard_files()
    originals={k:f.read_text(encoding='utf-8-sig').splitlines() for k,f in files.items()}
    result={}
    for key,(doc,excerpt) in BASIS.items():
        line=next((i for i,t in enumerate(originals[doc],1) if excerpt in t),None)
        if line is None:
            raise ValueError(f'验收依据已变更，请核对 {DOCS[doc]} 的「{excerpt}」并更新对应规则：{key}')
        result[key]=f'{doc} · {Path(DOCS[doc]).name}:{line}「{excerpt}」'
    return result

def strings(el):
    return [''.join(p.itertext()) for p in el.iter(A+'t')]

def para_text(p):
    return ''.join((n.text or '') if n.tag==A+'t' else '\v' for n in p.iter() if n.tag in (A+'t',A+'br'))

def paras(sh):
    return [para_text(p) for p in sh.findall(f'{P}txBody/{A}p')]

def plain(sh): return ''.join(strings(sh))
def name(sh):
    n=sh.find(f'./*/{P}cNvPr')
    return n.get('name','') if n is not None else ''

def rect(sh):
    x=sh.find(f'./{P}spPr/{A}xfrm')
    if x is None:x=sh.find(f'./{P}grpSpPr/{A}xfrm')
    if x is None:return None
    off,ext=x.find(A+'off'),x.find(A+'ext')
    if off is None or ext is None:return None
    return tuple(int(el.get(k))/12700 for el,k in ((off,'x'),(off,'y'),(ext,'cx'),(ext,'cy')))

def rels(z,path):
    fold,file=posixpath.split(path)
    fn=posixpath.join(fold,'_rels',file+'.rels')
    if fn not in z.namelist():return {}
    return {e.get('Id'):(e.get('Type').rsplit('/',1)[1],posixpath.normpath(posixpath.join(fold,e.get('Target'))).lstrip('/'))
            for e in ET.fromstring(z.read(fn)) if e.get('TargetMode')!='External'}

def ordered(z):
    pres='ppt/presentation.xml'
    table=rels(z,pres)
    return [table[e.get(R+'id')][1] for e in ET.fromstring(z.read(pres)).findall(f'./{P}sldIdLst/{P}sldId')]

def shapes(z,path):
    tree=ET.fromstring(z.read(path)).find(f'{P}cSld/{P}spTree')
    return [o for o in tree if o.tag in {P+'sp',P+'grpSp',P+'pic',P+'graphicFrame',P+'cxnSp',P+'contentPart'}]

def noted(z,path):
    notes=next((v for k,v in rels(z,path).values() if k=='notesSlide'),None)
    if notes:
        for sh in shapes(z,notes):
            if sh.find(f'./{P}nvSpPr/{P}nvPr/{P}ph[@type="body"]') is not None:
                return '\n'.join(paras(sh))
    return ''

def families(sh):
    props=[r.find(A+'rPr') for r in sh.findall(f'./{P}txBody/{A}p/{A}r') if plain(r).strip()]
    return [(p.find(A+'ea') if p is not None else None, p.find(A+'latin') if p is not None else None) for p in props]

def sizes(sh):
    return [int(v.get('sz'))/100 if v is not None and v.get('sz') else None
            for p in sh.findall(f'./{P}txBody/{A}p') for r in p.findall(A+'r') if plain(r).strip() for v in [r.find(A+'rPr')]]

def form(sh):
    # Only properties affecting text placement. Ignore creation IDs, run splits, emphasis and colour.
    b=sh.find(f'{P}txBody/{A}bodyPr')
    def layout(node):
        if node is None:
            return None
        attrs = dict(node.attrib)
        if node.tag == A+'bodyPr':
            # PowerPoint writes these defaults explicitly when cloning a text box.
            if attrs.get('vert') == 'horz':
                del attrs['vert']
            if attrs.get('rtlCol') in ('0', 'false'):
                del attrs['rtlCol']
        return node.tag, tuple(sorted(attrs.items())), tuple(layout(c) for c in node)
    return rect(sh), layout(b), tuple(layout(p.find(A+'pPr')) for p in sh.findall(f'./{P}txBody/{A}p')), tuple(sorted(set(str(v) for v in sizes(sh))))

def is_source(sh):
    return name(sh) in ('课文原文','研读｜原文','全文｜原文') and not plain(sh).lstrip().startswith('——')

_SECTION3_SUFFIXES = ('品读', '赏析', '辨析', '探究', '拓展', '鉴赏', '研析', '细读', '深读', '精析', '感悟', '延伸', '升华', '分析')

def kind(ss,idx):
    texts={plain(o).strip() for o in ss if plain(o).strip()}; ns={name(o) for o in ss}
    if ns & {'字词释义','第二词释义','研读｜释义','研读｜词义板','研读｜词义板头'} or ('词义解释' in texts):return '释词'
    if '文言知识' in texts:return '总结'
    if len(texts)==1:
        only=next(iter(texts))
        is_transition_layout=(len(ss)<=4 and not any('｜' in n for n in ns) and 2<=len(only)<=6 and not re.search(r'[。！？；，、：:?]', only))
        if only in ('古文精读','古文通读','语段研读','总结与收获') or only.endswith(_SECTION3_SUFFIXES) or is_transition_layout:
            return '环节'
    if any(n.startswith('交互｜') for n in ns):return '其他研读'
    if '古文通读' in texts or any(n.startswith('通读｜') for n in ns):return '通读'
    if any(n.startswith(('表格｜','组件｜')) for n in ns):return '其他研读'
    if '语段研读' in texts or '研读｜原文' in ns:return '其他研读'
    if any(n.startswith('品读｜') for n in ns) or any(t.endswith(_SECTION3_SUFFIXES) for t in texts):return '第三环节'
    if '全文｜原文' in ns or (idx==2 and ('课文篇名' in ns or any(is_source(o) for o in ss))):return '全文'
    return '其他'

def manual_groups_for(k):return (['全文','通读'] if k=='通读' else [k])

def definition_entries(paragraphs):
    """A heading or an explicitly marked second sense starts an entry, not a wrapped continuation."""
    current=''
    for line in paragraphs:
        line=line.strip()
        if not line:continue
        if current and (re.match(r'^[^：，。！？；]{1,24}：',line) or line.startswith(('（古）','（今）'))):
            yield current
            current=''
        current+=line
    if current:yield current

def audit(pptx, *, level=None, scope='lesson', catalog=None):
    basis=rules()
    errors=[];todo=[];inventory=defaultdict(list); notes=[]; performed=Counter()
    def entry(page,code,msg):
        return dict(page=page,rule=code,message=msg,basis=basis[code])
    def pending(i,rule,msg):todo.append(entry(i,rule,msg))
    def test(i,code,ok,msg,extra=()):
        performed[code]+=1
        if not ok:
            e=entry(i,code,msg)
            if extra:e['basis']+='；'+'；'.join(basis[x] for x in extra)
            errors.append(e)
    # L1 fixed-component shape. Other levels are checked against their native source by visual review until mapped.
    donor=None
    if level=='L1':
        with ZipFile(ROOT/'assets/母版/L1占位母版.pptx') as mz:
            donor=next(o for o in shapes(mz,ordered(mz)[3]) if plain(o)=='起因')
    elif level is not None and level not in ('L2','L3'):raise ValueError('级别必须为 L1、L2 或 L3')
    base_forms={}
    fulltext_title = ''
    total=0;summary=[]; transitions=[]; component_pages=[]; headings=defaultdict(list)
    with ZipFile(pptx) as z:
        paths=ordered(z)
        total=len(paths)
        for i,path in enumerate(paths,1):
            ss=shapes(z,path);kind_=kind(ss,i);inventory[kind_].append(i)
            ns={name(o) for o in ss}; texts=[plain(o) for o in ss if plain(o)]
            textset=set(texts)
            if ns & {'全文｜原文','研读｜原文'}:component_pages.append(i)
            if kind_=='环节' and len(textset)==1:headings[next(iter(textset))].append(i)
            if kind_=='总结':summary.append(i)
            if kind_=='环节' and '总结与收获' in textset:transitions.append(i)
            n=noted(z,path);notes.append(n)
            for o in ss:
                for sh in o.iter(P+'sp'):
                    ph=sh.find(f'{P}nvSpPr/{P}nvPr/{P}ph')
                    if ph is not None and ph.get('type','obj') in ('title','ctrTitle','subTitle','body','obj'):
                        val=plain(sh).strip()
                        test(i,'编辑态占位',bool(val) and val!='vv' and not val.startswith(('单击此处添加','Click to add')),f'{name(sh)}：残留默认占位框')
            if kind_=='其他':pending(i,'页序','未识别页型；须对照稿件和规范核实该页。')
            for o in ss:
                if name(o) in ('全文｜篇名', '品读｜篇名', '课文篇名'):
                    t_val = plain(o).strip()
                    if t_val and not fulltext_title:
                        fulltext_title = t_val
                    has_outer_book_marks = bool(re.fullmatch(r'《[^《》]+》(?:[（(][^）)]+[）)])?', t_val))
                    test(i, '篇名书名号', not has_outer_book_marks, f'{name(o)} 不应加外层书名号：{t_val}')
            if fulltext_title:
                for o in ss:
                    if name(o) == '研读｜出处':
                        c_val = plain(o).strip()
                        if c_val:
                            test(
                                i,
                                '研读出处',
                                citation_matches_title(c_val, fulltext_title),
                                f'研读｜出处误写为「{c_val}」，应使用本课篇名「{default_lesson_citation(fulltext_title)}」',
                            )
            originals=[o for o in ss if is_source(o)]
            if kind_ in ('全文','通读','释词'):
                if len(originals)!=1:
                    pending(i,'原文可编辑','不能凭对象名称定位唯一原文，逐页检查实际文本框。')
                    if not any(o.tag==P+'sp' and len(plain(o).strip())>=2 and plain(o) not in ('古文通读','词义解释','语段研读') for o in ss):
                        test(i,'原文可编辑',False,'未找到可编辑原文文本对象')
            for o in originals:
                # The two fixed components take continuous source paragraphs. Other specialised boards may quote excerpts side-by-side.
                if kind_ not in ('全文','通读','释词'):continue
                paragraphs=paras(o);txt=''.join(paragraphs)
                test(i,'原文可编辑',o.tag==P+'sp' and bool(txt.strip()),f'{name(o)} 不是有正文的原生文字框。')
                test(i,'原文自然折行',not any('\v' in t for t in paragraphs),f'{name(o)}：有手动换行（a:br）；应保留稿件段落、由 PowerPoint 自然折行。',('全文自然折行',) if kind_ in ('全文','通读') else ())
                if catalog and not catalog.get('paragraphs'):
                    pending(i,'原句来源','未识别原文段落，请对照逐字稿检查。')
                if catalog and catalog.get('paragraphs'):
                    source=catalog['paragraphs']
                    flat=''.join(source); visible=txt.replace('\v','')
                    parts=[v for v in re.split(r'…{2,}',visible) if v]
                    pos=0
                    for v in parts:
                        at=flat.find(v,pos)
                        if at<0:break
                        pos=at+len(v)
                    else:at=0 if parts else -1
                    test(i,'原句来源',at>=0,'原文无法按字序在稿中定位；核对改字或节录范围。')
                    if kind_ in ('全文','通读'):
                        if flat==visible and source!=paragraphs:
                            pending(i,'原文分段','成品与带标记稿段界不同；按本课《考点全解》判定，无另定分段才依原稿。')
                        elif flat!=visible:
                            pending(i,'原文分段','未整篇同屏；核对节录/分页是否符合篇幅和稿件要求。')
                    elif len(paragraphs)>1 and any(visible in s for s in source):
                        test(i,'原文自然折行',False,'同一段原句被拆成多个 PowerPoint 段落；应按板宽自然折行。')
                for p in o.findall(f'{P}txBody/{A}p'):
                    if not plain(p).strip():continue
                    pp=p.find(A+'pPr')
                    align=pp.get('algn') if pp is not None else None
                    if align is not None:
                        test(i,'原文左对齐和缩进',align in ('l','just'),f'正文应为左起自然排版（左对齐或两端对齐），实际 algn={align!r}。')
                    rp=p.find(f'{A}r/{A}rPr')
                    if pp is not None and pp.get('indent') is not None and rp is not None and rp.get('sz'):
                        indent_pt = int(pp.get('indent')) / 12700
                        sz = int(rp.get('sz')) / 100
                        if align == 'just':
                            ok_indent = (2 * sz - 1.5) <= indent_pt <= (2.40 * sz + 0.5)
                        else:
                            ok_indent = abs(indent_pt - 2 * sz) < 1
                        test(i,'原文左对齐和缩进',ok_indent,'原生首行缩进不等于两字。')
                    elif kind_ in ('全文','通读','释词'):
                        pending(i,'原文左对齐和缩进','段落属性继承：用 PowerPoint 确认有效首行缩进。')
                if kind_=='全文':base_forms[txt]=(form(o),tuple(paragraphs),i)
                if kind_=='通读':
                    first=base_forms.get(txt)
                    if first:
                        if scope=='group':
                            test(i,'全文连续状态',(form(o),tuple(paragraphs))==first[:2],f'同段正文与第 {first[2]} 页的文本框、段落版式、字号或换行不一致。')
                        elif (form(o),tuple(paragraphs))!=first[:2]:
                            pending(i,'全文连续状态',f'同段正文与第 {first[2]} 页字号或版式有微调，实图确认不跳行即可。')
                    else:pending(i,'全文连续状态','未找到相同文本的无框全文基准；核对是否分段通读。')
                for j,obj in enumerate(ss):
                    if name(obj).startswith(('刷色｜','研读｜刷条｜','通读线框｜','通读｜结构框','通读｜刷条')):
                        test(i,'刷色层次',j<ss.index(o),f'{name(obj)} 的层级在原文之上。')
            if kind_=='释词':
                if scope=='group':
                    test(i,'固定板头','词义解释' in textset,'一级标签须为“词义解释”，分类标签不能代替板头。',('词义板头',))
                elif '词义解释' not in textset:
                    pending(i,'固定板头','当前右栏板头非“词义解释”（如句意/释义扩展），请结合教学意图确认。')
                has_syntax_board = any(name(obj).startswith('板子｜句式') or '句式' in name(obj) for obj in ss)
                has_study_brush = any(name(obj).startswith(('刷色｜','研读｜刷条｜')) for obj in ss)
                if not has_syntax_board:
                    test(i,'刷色层次',has_study_brush,'词义解释页缺少左侧原文高亮刷条（研读｜刷条｜），请补充当前讲词所在分句高亮。')
                defs=[o for o in ss if name(o) in ('字词释义','第二词释义','研读｜释义')]
                if not defs:pending(i,'词义字体','未识别独立释义正文对象，不能自动判定词义字体。')
                for o in defs:
                    py_chars=set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ()/·,，、\'’ （）')
                    e_chars=set('eēéěèêEĒÉĚÈÊ')
                    for r in o.iter(A+'r'):
                        r_txt=plain(r)
                        if not r_txt.strip():continue
                        rpr=r.find(A+'rPr')
                        ea=rpr.find(A+'ea') if rpr is not None else None
                        latin=rpr.find(A+'latin') if rpr is not None else None
                        is_py=all(ch in py_chars for ch in r_txt) and any(ch.isalpha() or ch in 'āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜüÜ' for ch in r_txt)
                        is_py_paren=(r_txt.strip() in ('(',')','()','（','）','（）'))
                        for node in [ea,latin]:
                            face=node.get('typeface') if node is not None else None
                            if not face or face.startswith('+'):
                                pending(i,'词义字体','存在继承字形；用 PowerPoint 确认实际中西文字体。')
                            elif is_py:
                                if all(ch in e_chars for ch in r_txt.strip()):
                                    test(i,'词义字体',face=='澳声通拼音鼎楷-简',f'{name(o)} 拼音 e 音“{r_txt}”使用“{face}”，应使用澳声通拼音鼎楷-简。')
                                else:
                                    test(i,'词义字体',face in ('澳声通拼音文楷Medium','澳声通拼音鼎楷-简'),f'{name(o)} 拼音“{r_txt}”使用“{face}”，应使用澳声通拼音文楷Medium（e 音用澳声通拼音鼎楷-简）。')
                            elif is_py_paren:
                                test(i,'词义字体',face in ('江城圆体 500W','澳声通拼音文楷Medium'),f'{name(o)} 括号“{r_txt}”使用“{face}”，应使用江城圆体 500W 或澳声通拼音文楷Medium。')
                            else:
                                test(i,'词义字体',face=='江城圆体 500W',f'{name(o)} 使用“{face}”，词头、释义应使用江城圆体 500W。')
                    for text in definition_entries(paras(o)):
                        test(i,'词条句号',text.rstrip('”’」』）').endswith('。'),f'释义条目缺少句号：{text}')
                    if '通假字' in textset and re.search(r'：通[“「]',plain(o)):
                        test(i,'通假字',False,'通假字释义用“同”，不用“通”。')
            for o in ss:
                if not name(o).startswith(('通读花字｜','通读｜结构花字')):continue
                if donor is not None:
                    test(i,'结构花字母版',set(sizes(o))==set(sizes(donor)),f'“{plain(o)}”字号 {sizes(o)}，与本级母版 {sizes(donor)} 不同。',('结构花字',))
                    def effects(x):
                        b=x.find(f'{P}txBody/{A}bodyPr')
                        def clean(el):
                            return (el.tag,sorted(el.attrib.items()),tuple(clean(ch) for ch in el))
                        return tuple(clean(ch) for ch in b if ch.tag in (A+'scene3d',A+'sp3d')) if b is not None else ()
                    test(i,'结构花字母版',effects(o)==effects(donor),f'“{plain(o)}”缺失或更改了本级结构花字的立体字效。',('结构花字',))
                    want=donor.find(f'.//{A}rPr/{A}solidFill/{A}srgbClr')
                    colors=[p.find(f'{A}rPr/{A}solidFill/{A}srgbClr') for p in o.iter(A+'r') if plain(p).strip()]
                    if want is not None and all(c is not None for c in colors):
                        test(i,'结构花字',all(c.get('val')==want.get('val') for c in colors),'结构花字不是母版指定黄色。')
                    else:pending(i,'结构花字','颜色继承主题或使用其他填充；请直接与母版对照。')
                else:pending(i,'结构花字母版','请与本级母版结构花字字号、字效对照。')
            if re.search(r'【[^】]+】',n):
                test(i,'备注口播',False,'备注保留了制作标记【】。')
            # Hard Gate: check disallowed ASCII punctuation inside CJK-bearing visible text
            slide_punct_checked = False
            for o in ss:
                txt_o = plain(o).strip()
                if not txt_o:
                    continue
                bad_p = find_ascii_punctuation_errors(txt_o)
                if bad_p:
                    test(i, '标点', False, f'{name(o)} 含英文标点 {" ".join(bad_p)}：{txt_o[:28]}')
                    slide_punct_checked = True
            if not slide_punct_checked:
                test(i, '标点', True, '')
            # Hard Gate 3: check obvious out-of-canvas clipping on core content/callout shapes
            for o in ss:
                nm_o = name(o)
                if nm_o.startswith(('花字｜','板子｜','全文｜原文','研读｜原文','品读｜原文','研读｜释义')) and plain(o).strip():
                    rc_o = rect(o)
                    if rc_o and (rc_o[0] < -8 or rc_o[1] < -8 or rc_o[0] + rc_o[2] > 968 or rc_o[1] + rc_o[3] > 548):
                        test(i,'编辑态占位',False,f'{nm_o} 超出 960×540 画布边界 {tuple(round(v,1) for v in rc_o)}')
        if scope=='lesson':
            test(1,'页序',headings.get('古文精读')==[1],'首页须为固定封面“古文精读”。')
            read,study=headings.get('古文通读',[]),headings.get('语段研读',[])
            test(0,'页序',len(read)==len(study)==1 and read[0]<study[0],'整课应先“古文通读”、后“语段研读”，各有一张固定环节页。')
            test(total,'唯一总结',summary==[total] and transitions==[total-1],'应以一张“总结与收获”过渡页和唯一总结正文结束。',('总结正文',))
            if catalog and catalog.get('recording'):
                flatten = normalize_spoken_for_compare
                expected=''.join(flatten(t['text']) for t in catalog['recording'])
                actual=''.join(flatten(t) for t in notes)
                pos=0
                for j,(a,b) in enumerate(zip(actual,expected)):
                    if a!=b:pos=j;break
                else:pos=min(len(actual),len(expected))
                cursor=0
                bad=total
                for j,t in enumerate(notes,1):
                    cursor+=len(flatten(t))
                    if pos<cursor:bad=j;break
                test(bad,'备注口播',actual==expected,f'全课备注与录音稿第 {pos+1} 字起不同；稿件「{expected[pos:pos+18]}」，成品「{actual[pos:pos+18]}」。')
            else:pending(0,'备注口播','未取得可解析的口播，未自动比对整篇备注。')
    for label,pg in inventory.items():
        for group in manual_groups_for(label):
            for key,msg in MANUAL[group]:pending(pg,key,msg)
    for key,msg in MANUAL['全课']:pending('全课',key,msg)
    def uniq(seq):
        return list({json.dumps(v,ensure_ascii=False):v for v in seq}.values())
    errors=uniq(errors);todo=uniq(todo)
    files=standard_files()
    return {'pptx':str(Path(pptx).resolve()),'standards':[str(files[k]) for k in ('重要问题','排版规范')],
            'scope':scope,'pages':total,'types':dict(inventory),'component_pages':component_pages,
            'machine':('不通过' if errors else '已执行的机器项无错误'),
            'acceptance':'待修正并复核' if errors else '待逐页实图和稿件复核',
            'executed':list(performed),'errors':errors,'pending':todo}

def display(rep):
    lines=[f'{rep["machine"]}｜{rep["pages"]} 页｜{rep["acceptance"]}']
    for status,data in [('错误',rep['errors']),('待核',rep['pending'])]:
        for x in data:
            page=x['page']
            if isinstance(page,list):page='、'.join(map(str,page))
            lines.append(f'[{status}] {page or "全课"} · {x["rule"]}：{x["message"]}  依据：{x["basis"]}')
    return '\n'.join(lines)

