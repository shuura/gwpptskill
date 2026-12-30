"""Read both source standards; audit the saved presentation or just check edit-mode prompts."""
from pathlib import Path
import argparse, sys, zipfile, posixpath, json, re
sys.stdout.reconfigure(encoding="utf-8")
from xml.etree import ElementTree as E
P="http://schemas.openxmlformats.org/presentationml/2006/main"
A="http://schemas.openxmlformats.org/drawingml/2006/main"
R="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
def check(file):
    issues=[]
    with zipfile.ZipFile(file) as z:
        pres=E.fromstring(z.read("ppt/presentation.xml"))
        links={r.get("Id"):r.get("Target") for r in E.fromstring(z.read("ppt/_rels/presentation.xml.rels"))}
        for i,slide in enumerate(pres.findall(f"./{{{P}}}sldIdLst/{{{P}}}sldId"),1):
            key=posixpath.normpath(posixpath.join("ppt",links[slide.get(f"{{{R}}}id")])).lstrip("/")
            for sh in E.fromstring(z.read(key)).iter(f"{{{P}}}sp"):
                ph=sh.find(f"./{{{P}}}nvSpPr/{{{P}}}nvPr/{{{P}}}ph")
                if ph is None or ph.get("type","obj") not in ("title","ctrTitle","subTitle","body","obj"):continue
                t="".join(v.text or "" for v in sh.iter(f"{{{A}}}t")).strip()
                if not t or t == "vv" or t.startswith(("单击此处添加","Click to add")):
                    issues.append(f"第{i}页：{ph.get('type','obj')} 默认占位框")
    if issues:raise SystemExit("\n".join(issues))

def _catalog_from_text(source, recording):
    from harness_gate import (read_transcript_text, extract_transcript_spoken_text,
                              split_recording_sentences, _spoken_lines, _cut_post_lesson)
    tables = []
    if source and source.suffix.lower() == '.docx':
        from read_source import docx_content
        lines, tables = docx_content(source)
        raw = _cut_post_lesson('\n'.join(text for text, _ in lines))
    else:
        raw = _cut_post_lesson(read_transcript_text(source)) if source else ''
    # Prefer explicit originals. Tables and ordinary narration are not interchangeable.
    paras = re.findall(r'(?m)^[ \t]*>[ \t]*([^\n]+)', raw)
    paras = [p.strip() for p in paras if not p.strip().startswith(('配套说明', '说明：', '说明:'))]
    if not paras and tables:
        paras = [row[0] for table in tables for row in table['rows']
                 if len(row)==1 and '【' not in row[0] and re.search('[。！？]',row[0])]
    if not paras and '【全文展示页】' in raw:
        block = re.split(r'【环节(?:名称)?[：:]|\n#', raw.split('【全文展示页】', 1)[1], 1)[0]
        for match in re.findall(r'【([^【】]+[。！？][^【】]*)】', block):
            paras.extend(line.strip() for line in match.splitlines() if line.strip())
    if not paras:
        paras = [m.strip() for m in re.findall(r'(?m)^[ \t]*\|([^|\n]+)\|[ \t]*$', raw)
                 if '【' not in m and re.search('[。！？]', m)]
    if not paras:
        paras = re.findall(r'【出示[「“]([^」”]+)[」”]】', raw)
    quoted_show_re = re.compile(r'^(?:"([^"]+)"|“([^”]+)”|「([^」]+)」|『([^』]+)』)$')
    show_cue_re = re.compile(r'【(?:出示|展示|呈现)[^】]*】')
    if not paras:
        after_show = False
        for line in raw.splitlines():
            st = line.strip()
            if not st:
                continue
            if show_cue_re.search(st):
                after_show = True
                continue
            if after_show:
                mq = quoted_show_re.fullmatch(st)
                if mq:
                    inner = next(g for g in mq.groups() if g is not None).strip()
                    if re.search(r'[。！？]', inner):
                        paras.append(inner)
                        continue
                after_show = False
    if recording:
        spoken = _spoken_lines(recording.read_text(encoding='utf-8-sig'))
    else:
        full_orig_norm = re.sub(r'\s+', '', ''.join(paras))
        kept_lines = []
        after_show = False
        for line in raw.splitlines():
            st = line.strip()
            if st.startswith(('|', '>')):
                continue
            if not st:
                kept_lines.append(line)
                continue
            if after_show:
                mq = quoted_show_re.fullmatch(st)
                if mq:
                    inner = next(g for g in mq.groups() if g is not None).strip()
                    inner_norm = re.sub(r'\s+', '', inner)
                    if (full_orig_norm and len(inner_norm) >= 10 and inner_norm in full_orig_norm) or (
                        not full_orig_norm and len(inner_norm) >= 15 and re.search(r'[。！？]', inner)
                    ):
                        continue
                after_show = False
            if show_cue_re.search(st):
                after_show = True
            kept_lines.append(line)
        spoken = extract_transcript_spoken_text('\n'.join(kept_lines))
    sents = split_recording_sentences(spoken)
    if recording and not sents:
        raise ValueError('录音稿没有可核对的口播')
    return {'paragraphs': paras, 'recording': [{'text': x} for x in sents]}


def audit_entry(args):
    from final_review import audit,display,rules,DOCS,standard_files
    source,recording=args.source,args.recording
    if recording and not recording.is_file(): raise ValueError(f"找不到录音稿：{recording}")
    data=None
    if source:
        if not source.is_file(): raise ValueError(f'找不到原稿：{source}')
        suf = source.suffix.lower()
        if suf == '.pdf':
            if not recording: raise ValueError('带标记 PDF 需要同时提供 --recording 录音稿.md')
            from lesson_source import catalog
            data=catalog(source,recording)
        elif suf in ('.md', '.txt', '.docx'):
            data=_catalog_from_text(source, recording)
        else:
            raise ValueError('该来源格式未接入：不传 --source 可检查成品结构，再人工对原稿')
    elif recording:
        data=_catalog_from_text(None, recording)
    rep=audit(args.pptx,level=args.level,scope=args.scope,catalog=data)
    if getattr(args, 'geom', False):
        from com_geometry_audit import audit_pptx_file
        grep = audit_pptx_file(args.pptx)
        rep['geom_audit'] = grep
        rep['executed'].append('COM几何')
        for gw in grep['warnings']:
            rep['pending'].append(dict(page=gw['page'], rule=f"COM几何｜{gw['code']}", message=gw['message'], basis='COM实测字形包围盒'))
        for ge in grep['errors']:
            rep['errors'].append(dict(page=ge['page'], rule=f"COM几何｜{ge['code']}", message=ge['message'], basis='COM实测字形包围盒断言'))
    else:
        rep['pending'].append(dict(page='全课', rule='COM几何', message='已跳过，压字、溢出须另查。', basis='仅检查静态 XML'))
    required=set(rep['component_pages'])
    basis=rules()
    def finding(i,msg):
        rep['errors'].append(dict(page=i,rule='正式页组溯源',message=msg,basis=basis['录音与画面']+'；'+basis['页组溯源']))
    if args.components:
        if not source:raise ValueError('--components 需要同时提供 --source')
        if not args.level:raise ValueError('--components 需要 --level，按本课级别核对母版')
        from component_review import review_components
        covered,issues=review_components(args.pptx,args.components,source,recording,args.level)
        for i,msg in issues:finding(i,msg)
        if not issues:
            missing=required-covered
            if missing:finding(sorted(missing),'固定组件页未在画面简表绑定原稿。')
        rep['source_checked_pages']=sorted(covered)
        rep['executed'].append('正式页组溯源')
    elif required:
        rep['pending'].append(dict(page=sorted(required),rule='正式页组溯源',message='已识别固定组件页；如需逐组件强绑定校验可附加 --components 画面简表，日常整课通过双源审计与实图抽检即可。',basis=basis['录音与画面']+'；'+basis['页组溯源']))
    if rep['errors']:rep.update(machine='不通过',acceptance='待修正并复核')
    if args.report:
        path=args.report
        if path.suffix.lower() not in ('.txt','.md','.json'):
            raise ValueError('--report 只接受 .json、.txt 或 .md，以免覆盖课件')
        protected=[args.pptx,source,recording,args.components,*standard_files().values()]+[Path(__file__).resolve().parents[1]/v for v in DOCS.values()]
        if path.resolve() in [v.resolve() for v in protected if v]:raise ValueError('报告不能覆盖输入文件或规则原件')
        path.parent.mkdir(parents=True,exist_ok=True)
        path.write_text(json.dumps(rep,ensure_ascii=False,indent=2) if path.suffix.lower()=='.json' else display(rep)+'\n',encoding='utf-8')
    print(display(rep))
    return 1 if rep['errors'] else 0

def main():
    p=argparse.ArgumentParser();m=p.add_subparsers(dest="mode",required=True);m.add_parser("rules");m.add_parser("check").add_argument("pptx")
    a=m.add_parser('audit',help='对照两份规则检查实际成品')
    a.add_argument('pptx',type=Path)
    a.add_argument('--level',choices=['L1','L2','L3'])
    a.add_argument('--scope',choices=['lesson','group'],default='lesson')
    a.add_argument('--geom',action='store_true',default=True,help='启用 PowerPoint COM 实测字形包围盒几何体检（默认开启）')
    a.add_argument('--no-geom',dest='geom',action='store_false',help='跳过 COM 几何体检，仅查静态 XML')
    for opt in ('source','recording','components','report'):a.add_argument('--'+opt,type=Path)
    args=p.parse_args()
    try:
        from auto_update import maybe_sync_in_background
        maybe_sync_in_background()
    except Exception:
        pass
    if args.mode=="rules":
        rule_file=Path(__file__).resolve().parents[1]/'references'/'现行制作规范.md'
        print(f"{rule_file}\n{rule_file.read_text(encoding='utf-8-sig')}")
    elif args.mode=='check':check(args.pptx)
    else:
        try:return audit_entry(args)
        except (OSError,ValueError,ImportError,zipfile.BadZipFile) as exc:p.exit(2,f'验收未完成：{exc}\n')
    return 0
if __name__=="__main__":sys.exit(main())
