"""Resolve structured screen decisions against the user's marked manuscript."""
import re
from read_source import intake
from study_group import fields, require, validate

def resolve(source, plan):
    fields(plan, ('original_cue','title_paragraph','states'), '正式页组')
    data = intake(source, include_digest=False)
    cues = {c['id']:c for c in data['cues']}
    paragraphs = {p['id']:p for p in data['paragraphs']}
    require(plan['original_cue'] in cues, '原稿没有指定的出示原文标记')
    origin = cues[plan['original_cue']]
    m = re.fullmatch(r'出示原文[：:](.+)',origin['text'])
    require(m, '原文必须来自【出示原文：…】')
    original = m[1].strip()
    title = paragraphs.get(plan['title_paragraph'])
    names = re.findall(r'《[^《》]+》',title['raw']) if title else []
    require(len(names)==1, '篇名须来自仅含一个书名号标题的稿件段落')
    require(isinstance(plan['states'],list) and plan['states'], '至少需要一个状态')
    out = []
    released = {}
    last = (int(origin['paragraph'][1:]),origin['at'])
    focus = None
    for n, s in enumerate(plan['states'],1):
        w = f'第 {n} 个状态'
        fields(s,('trigger','after','highlight','red','visible'),w)
        cue = cues.get(s['trigger'])
        require(cue is not None,w+'：原稿找不到触发标记')
        pid = cue['paragraph']
        previous = cues.get(s['after']) if s['after'] else None
        require(not s['after'] or (previous and previous['paragraph']==pid),w+'：口播起点不在当前段落')
        a = previous['at'] if previous else 0
        end = cue['at']
        require((int(pid[1:]),a)>=last and a<=end and (int(pid[1:]),end)>last,w+'：口播区间逆序或重复')
        require(not any(a<c['at']<end for c in cues.values() if c['paragraph']==pid),w+'：跨过稿内画面标记，请先核对分合')
        last = int(pid[1:]),end
        notes = paragraphs[pid]['spoken'][a:end]
        text = cue['text']
        if text.startswith('释义板：'):
            definition = text.removeprefix('释义板：').strip().rstrip('。')+'。'
            require('：' in definition,w+'：释义板只给了指令，不能自动编写释义')
            released[cue['id']] = definition
        else:
            require(text=='高亮' or text.startswith('高亮：'),w+'：此标记不属于显式词义页组')
        h = s['highlight']
        require(isinstance(h,dict) and isinstance(h.get('text'),str),w+'：缺少刷色范围')
        if text.startswith('高亮：'):
            require(h['text'].rstrip('，。；')==text[3:].strip().rstrip('，。；'),w+'：刷色与稿定范围不符')
        elif text=='高亮':
            require(h['text'] in notes,w+'：未指定范围的刷色须能在当前口播找到原句')
        else:
            require(h==focus or definition.split('：')[0] in h['text'],w+'：刷色与当前释词无关')
        focus = h
        ids=s['visible']
        require(isinstance(ids,list) and all(isinstance(k,str) and k in released for k in ids)
                and len(ids)==len(set(ids)),w+'：释义必须引用本组已揭晓的释义标记')
        if text.startswith('释义板：'):
            require(cue['id'] in ids,w+'：遗漏当前稿定释义')
        out.append(dict(kind='definitions',source=cue['id'],notes=notes,highlight=h,red=s['red'],
                        definitions=[released[k] for k in ids]))
    return validate(dict(original=original,citation='——选自'+names[0],states=out))
