"""Read both source standards; audit the saved presentation or just check edit-mode prompts."""
from pathlib import Path
import argparse, sys, zipfile, posixpath, json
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
def audit_entry(args):
    from final_review import audit,display,rules,DOCS,standard_files
    source,recording=args.source,args.recording
    if recording and (not source or source.suffix.lower()!='.pdf'):
        raise ValueError('--recording 须配合支持的带标记 PDF')
    data=None
    if source:
        if not source.is_file(): raise ValueError(f'找不到原稿：{source}')
        if source.suffix.lower()=='.pdf':
            if not recording: raise ValueError('带标记 PDF 需要同时提供 --recording 录音稿.md')
            from lesson_source import catalog
            data=catalog(source,recording)
        elif source.suffix.lower()!='.docx':
            raise ValueError('该来源格式未接入：不传 --source 可检查成品结构，再人工对原稿')
    rep=audit(args.pptx,level=args.level,scope=args.scope,catalog=data)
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
    for opt in ('source','recording','components','report'):a.add_argument('--'+opt,type=Path)
    args=p.parse_args()
    if args.mode=="rules":
        rule_file=Path(__file__).resolve().parents[1]/'references'/'现行制作规范.md'
        print(f"{rule_file}\n{rule_file.read_text(encoding='utf-8-sig')}")
    elif args.mode=='check':check(args.pptx)
    else:
        try:return audit_entry(args)
        except (OSError,ValueError,ImportError,zipfile.BadZipFile) as exc:p.exit(2,f'验收未完成：{exc}\n')
    return 0
if __name__=="__main__":sys.exit(main())
