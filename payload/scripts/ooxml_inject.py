"""Zero-clipboard OOXML shape pre-injector for classical-ppt-simple.

Clones native template shapes (<p:sp>, <p:grpSp>, <p:pic>, <p:cxnSp>) directly
from 小古文模板素材.pptx ('M') and 共用替换页-一页总结示例版.pptx ('S') into a
stage-1 scaffolded PPTX archive before PowerPoint COM lays out text and marks.

Key guarantees:
- Zero Windows clipboard usage (never calls Copy() / Paste()).
- Resolves <a:schemeClr> against the source deck's theme & clrMap into exact
  <a:srgbClr> values (preserving alpha/lumMod/lumOff/tint/shade children), so
  colors match 100% across L1/L2/L3/SHARED masters.
- Copies embedded image relationships (e.g. item10 thumbtack, item36 icon) with
  content-hash deduplication and updates slide .rels + [Content_Types].xml.
- Strips editor custom-data tag refs (<p:custDataLst>) to prevent dangling rIds.
- Maps 1-based slide indices via ppt/presentation.xml <p:sldIdLst> rather than
  assuming slideN.xml filenames match visual slide order.
"""
from __future__ import annotations

import copy
import hashlib
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

PRE_PREFIX = '__PRE__'

P_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
IMG_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'

_KNOWN_NAMESPACES = {
    'a': A_NS,
    'p': P_NS,
    'r': R_NS,
    'p14': 'http://schemas.microsoft.com/office/powerpoint/2010/main',
    'p15': 'http://schemas.microsoft.com/office/powerpoint/2012/main',
    'p16': 'http://schemas.microsoft.com/office/powerpoint/2015/main',
    'a14': 'http://schemas.microsoft.com/office/drawing/2010/main',
    'a16': 'http://schemas.microsoft.com/office/drawing/2014/main',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'lc': 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'dgm': 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'wpsdc': 'http://www.wps.cn/officeDocument/2017/drawingmlCustomData',
}

_CONTENT_TYPES = {
    'png': 'image/png',
    'jpg': 'image/jpeg',
    'jpeg': 'image/jpeg',
    'gif': 'image/gif',
    'bmp': 'image/bmp',
    'svg': 'image/svg+xml',
    'emf': 'image/x-emf',
    'wmf': 'image/x-wmf',
    'tif': 'image/tiff',
    'tiff': 'image/tiff',
    'wdp': 'image/vnd.ms-photo',
}

_SYS_CLR_FALLBACK = {
    'windowText': '000000',
    'window': 'FFFFFF',
    'btnFace': 'F0F0F0',
    'btnText': '000000',
}

_NV_TAGS = ('nvSpPr', 'nvGrpSpPr', 'nvPicPr', 'nvCxnSpPr', 'nvGraphicFramePr')


def _register_slide_namespaces() -> None:
    for prefix, uri in _KNOWN_NAMESPACES.items():
        ET.register_namespace(prefix, uri)


def pre_name(src_key: str, src_page: int, shape_id: int) -> str:
    return f'{PRE_PREFIX}{src_key}_{src_page}_{shape_id}'


def _parse_rels(zf: zipfile.ZipFile, rels_path: str) -> dict[str, tuple[str, str]]:
    if rels_path not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rels_path))
    out: dict[str, tuple[str, str]] = {}
    for rel in root:
        rid = rel.attrib.get('Id')
        if rid:
            out[rid] = (rel.attrib.get('Type', ''), rel.attrib.get('Target', ''))
    return out


def _ordered_slide_paths(zf: zipfile.ZipFile) -> list[str]:
    """Return slide XML zip paths ordered by ppt/presentation.xml <p:sldIdLst>."""
    pres_root = ET.fromstring(zf.read('ppt/presentation.xml'))
    pres_rels = _parse_rels(zf, 'ppt/_rels/presentation.xml.rels')
    sld_id_lst = pres_root.find(f'{{{P_NS}}}sldIdLst')
    if sld_id_lst is None:
        return []
    paths: list[str] = []
    for sld_id in sld_id_lst.findall(f'{{{P_NS}}}sldId'):
        rid = sld_id.attrib.get(f'{{{R_NS}}}id')
        if not rid or rid not in pres_rels:
            continue
        target = pres_rels[rid][1]
        full = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('ppt', target))
        paths.append(full)
    return paths


def _serialize_slide(root: ET.Element) -> bytes:
    """Serialize a slide XML while guaranteeing every prefix in mc:Ignorable is declared."""
    _register_slide_namespaces()
    xml_bytes = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    m_tag = re.search(rb'<p:sld\b[^>]*>', xml_bytes)
    if not m_tag:
        return xml_bytes
    open_tag = m_tag.group(0)
    m_ign = re.search(rb'mc:Ignorable="([^"]*)"', open_tag)
    if not m_ign:
        return xml_bytes
    prefixes = [p.decode('ascii', 'ignore') for p in m_ign.group(1).split() if p]
    add_decls = []
    kept_prefixes = []
    for pfx in prefixes:
        decl_pat = f'xmlns:{pfx}='.encode('ascii')
        if decl_pat in open_tag:
            kept_prefixes.append(pfx)
        elif pfx in _KNOWN_NAMESPACES:
            add_decls.append(f' xmlns:{pfx}="{_KNOWN_NAMESPACES[pfx]}"'.encode('ascii'))
            kept_prefixes.append(pfx)
    new_open = open_tag
    if kept_prefixes != prefixes:
        if kept_prefixes:
            new_open = new_open.replace(m_ign.group(0), f'mc:Ignorable="{" ".join(kept_prefixes)}"'.encode('ascii'))
        else:
            new_open = new_open.replace(b' ' + m_ign.group(0), b'').replace(m_ign.group(0), b'')
    if add_decls:
        new_open = new_open[:-1] + b''.join(add_decls) + b'>'
    return xml_bytes[:m_tag.start()] + new_open + xml_bytes[m_tag.end():]


def _rels_path_for(part_path: str) -> str:
    folder, fname = posixpath.split(part_path)
    return posixpath.join(folder, '_rels', f'{fname}.rels')


def _load_theme_colors(zf: zipfile.ZipFile, slide_path: str) -> dict[str, str]:
    """Resolve scheme color token (bg1/tx1/dk1/lt1/accent1..6/etc.) -> 6-hex RGB."""
    # Walk slide -> slideLayout -> slideMaster -> theme for accurate theme lookup
    slide_rels = _parse_rels(zf, _rels_path_for(slide_path))
    layout_path = None
    for _, (rtype, target) in slide_rels.items():
        if rtype.endswith('/slideLayout'):
            layout_path = posixpath.normpath(posixpath.join(posixpath.dirname(slide_path), target))
            break
    master_path = None
    if layout_path:
        layout_rels = _parse_rels(zf, _rels_path_for(layout_path))
        for _, (rtype, target) in layout_rels.items():
            if rtype.endswith('/slideMaster'):
                master_path = posixpath.normpath(posixpath.join(posixpath.dirname(layout_path), target))
                break
    theme_path = 'ppt/theme/theme1.xml'
    clr_map: dict[str, str] = {}
    if master_path and master_path in zf.namelist():
        m_root = ET.fromstring(zf.read(master_path))
        cm = m_root.find(f'{{{P_NS}}}clrMap')
        if cm is not None:
            clr_map = dict(cm.attrib)
        m_rels = _parse_rels(zf, _rels_path_for(master_path))
        for _, (rtype, target) in m_rels.items():
            if rtype.endswith('/theme'):
                cand = posixpath.normpath(posixpath.join(posixpath.dirname(master_path), target))
                if cand in zf.namelist():
                    theme_path = cand
                    break

    scheme: dict[str, str] = {}
    if theme_path in zf.namelist():
        t_root = ET.fromstring(zf.read(theme_path))
        cs = t_root.find(f'.//{{{A_NS}}}clrScheme')
        if cs is not None:
            for child in cs:
                key = child.tag.split('}')[-1]
                if len(child) == 0:
                    continue
                sub = child[0]
                sub_tag = sub.tag.split('}')[-1]
                if sub_tag == 'srgbClr' and sub.attrib.get('val'):
                    scheme[key] = sub.attrib['val'].upper()
                elif sub_tag == 'sysClr':
                    rgb = sub.attrib.get('lastClr') or _SYS_CLR_FALLBACK.get(sub.attrib.get('val', ''), '000000')
                    scheme[key] = rgb.upper()

    resolved = dict(scheme)
    for alias, target_key in clr_map.items():
        if target_key in scheme:
            resolved[alias] = scheme[target_key]
    return resolved


def _resolve_scheme_colors(elem: ET.Element, color_map: dict[str, str]) -> None:
    """Convert <a:schemeClr val='...'> into <a:srgbClr val='RRGGBB'> preserving transforms."""
    scheme_tag = f'{{{A_NS}}}schemeClr'
    srgb_tag = f'{{{A_NS}}}srgbClr'
    for node in elem.iter():
        if node.tag == scheme_tag:
            val = node.attrib.get('val', '')
            rgb = color_map.get(val)
            if rgb:
                node.tag = srgb_tag
                node.attrib.clear()
                node.attrib['val'] = rgb


def _strip_cust_data(elem: ET.Element) -> None:
    """Remove <p:custDataLst> elements whose r:id tags don't exist in target slides."""
    cust_tag = f'{{{P_NS}}}custDataLst'
    for parent in elem.iter():
        to_remove = [ch for ch in list(parent) if ch.tag == cust_tag]
        for ch in to_remove:
            parent.remove(ch)


def _find_top_shape(sp_tree: ET.Element, shape_id: int) -> ET.Element | None:
    sid_str = str(shape_id)
    for ch in sp_tree:
        for nv_tag in _NV_TAGS:
            nv = ch.find(f'{{{P_NS}}}{nv_tag}/{{{P_NS}}}cNvPr')
            if nv is not None:
                if nv.attrib.get('id') == sid_str:
                    return ch
                break
    return None


def _top_cnvpr(shape_elem: ET.Element) -> ET.Element | None:
    for nv_tag in _NV_TAGS:
        nv = shape_elem.find(f'{{{P_NS}}}{nv_tag}/{{{P_NS}}}cNvPr')
        if nv is not None:
            return nv
    return None


def _max_shape_id(root: ET.Element) -> int:
    mx = 1
    for nv in root.findall(f'.//{{{P_NS}}}cNvPr'):
        try:
            mx = max(mx, int(nv.attrib.get('id', '1')))
        except ValueError:
            pass
    return mx


def _reassign_ids(shape_elem: ET.Element, next_id: int) -> int:
    for nv in shape_elem.findall(f'.//{{{P_NS}}}cNvPr'):
        nv.attrib['id'] = str(next_id)
        next_id += 1
    return next_id


def _next_rid(rels_root: ET.Element) -> str:
    mx = 0
    for rel in rels_root:
        m = re.fullmatch(r'rId(\d+)', rel.attrib.get('Id', ''))
        if m:
            mx = max(mx, int(m.group(1)))
    return f'rId{mx + 1}'


def _ensure_content_type(ct_root: ET.Element, ext: str) -> None:
    ext = ext.lstrip('.').lower()
    if not ext:
        return
    for ch in ct_root:
        if ch.tag.endswith('}Default') and ch.attrib.get('Extension', '').lower() == ext:
            return
    mime = _CONTENT_TYPES.get(ext, 'application/octet-stream')
    el = ET.Element(f'{{{CT_NS}}}Default', {'Extension': ext, 'ContentType': mime})
    ct_root.insert(0, el)


class _SourceDeckCache:
    """Caches parsed slides, rels, and theme color maps for a source PPTX."""

    def __init__(self, path: Path):
        self.path = Path(path)
        self.zf = zipfile.ZipFile(self.path, 'r')
        self.slide_paths = _ordered_slide_paths(self.zf)
        self._slide_roots: dict[int, ET.Element] = {}
        self._slide_rels: dict[int, dict[str, tuple[str, str]]] = {}
        self._slide_colors: dict[int, dict[str, str]] = {}

    def close(self) -> None:
        self.zf.close()

    def get_shape(self, page_1based: int, shape_id: int) -> tuple[ET.Element, dict[str, tuple[str, str]], str, dict[str, str]]:
        if not (1 <= page_1based <= len(self.slide_paths)):
            raise ValueError(f'{self.path.name} has no slide {page_1based} (total {len(self.slide_paths)})')
        slide_path = self.slide_paths[page_1based - 1]
        if page_1based not in self._slide_roots:
            self._slide_roots[page_1based] = ET.fromstring(self.zf.read(slide_path))
            self._slide_rels[page_1based] = _parse_rels(self.zf, _rels_path_for(slide_path))
            self._slide_colors[page_1based] = _load_theme_colors(self.zf, slide_path)
        sp_tree = self._slide_roots[page_1based].find(f'.//{{{P_NS}}}spTree')
        if sp_tree is None:
            raise ValueError(f'{self.path.name} slide {page_1based} missing spTree')
        el = _find_top_shape(sp_tree, shape_id)
        if el is None:
            raise ValueError(f'{self.path.name} slide {page_1based} missing top-level shape id={shape_id}')
        return copy.deepcopy(el), self._slide_rels[page_1based], slide_path, self._slide_colors[page_1based]

    def read_bytes(self, zip_path: str) -> bytes:
        return self.zf.read(zip_path)


def inject_prototypes(
    target_pptx: Path,
    sources: dict[str, Path],
    slide_injections: dict[int, list[tuple[str, int, int]]],
) -> int:
    """Inject deduplicated prototype shapes directly into target_pptx in-place.

    Args:
        target_pptx: Path to the stage-1 PPTX file (must be closed in PowerPoint).
        sources: Mapping like {'M': MATERIAL_PATH, 'S': SHARED_PATH}.
        slide_injections: {1-based slide_idx: [(src_key, src_page, shape_id), ...]}.

    Returns:
        Total number of prototype shapes injected across all slides.
    """
    non_empty = {k: v for k, v in slide_injections.items() if v}
    if not non_empty:
        return 0

    _register_slide_namespaces()
    target_pptx = Path(target_pptx)
    tmp_pptx = target_pptx.with_suffix('.inject.tmp.pptx')

    src_caches = {k: _SourceDeckCache(p) for k, p in sources.items()}
    injected_total = 0

    try:
        with zipfile.ZipFile(target_pptx, 'r') as zin:
            target_slides = _ordered_slide_paths(zin)
            existing_names = set(zin.namelist())
            ct_root = ET.fromstring(zin.read('[Content_Types].xml'))
            ct_modified = False

            # Deduplicate copied media by sha256 -> target media path ('ppt/media/pre_inject_N.ext')
            media_by_hash: dict[str, str] = {}
            new_media_files: dict[str, bytes] = {}
            media_counter = 1

            modified_slides: dict[str, bytes] = {}
            modified_rels: dict[str, bytes] = {}

            for slide_idx, items in sorted(non_empty.items()):
                if not (1 <= slide_idx <= len(target_slides)):
                    raise ValueError(f'Target slide {slide_idx} out of range 1..{len(target_slides)}')
                dst_slide_path = target_slides[slide_idx - 1]
                dst_rels_path = _rels_path_for(dst_slide_path)

                dst_root = ET.fromstring(zin.read(dst_slide_path))
                dst_sp_tree = dst_root.find(f'.//{{{P_NS}}}spTree')
                if dst_sp_tree is None:
                    raise ValueError(f'Target slide {slide_idx} ({dst_slide_path}) missing spTree')

                if dst_rels_path in zin.namelist():
                    dst_rels_root = ET.fromstring(zin.read(dst_rels_path))
                else:
                    dst_rels_root = ET.Element(f'{{{PKG_REL_NS}}}Relationships')
                rels_modified = False

                # Track media target -> existing rId on this target slide
                slide_target_to_rid: dict[str, str] = {}
                for rel in dst_rels_root:
                    if rel.attrib.get('Type') == IMG_REL_TYPE:
                        slide_target_to_rid[rel.attrib.get('Target', '')] = rel.attrib.get('Id', '')

                next_id = _max_shape_id(dst_root) + 1
                seen_keys: set[tuple[str, int, int]] = set()

                for src_key, src_page, shape_id in items:
                    key = (src_key, int(src_page), int(shape_id))
                    if key in seen_keys:
                        continue
                    seen_keys.add(key)

                    sc = src_caches[src_key]
                    el, src_rels, src_slide_path, color_map = sc.get_shape(key[1], key[2])
                    _strip_cust_data(el)
                    _resolve_scheme_colors(el, color_map)

                    # Remap any image relationships inside the cloned shape
                    for node in el.iter():
                        for attr_k, attr_v in list(node.attrib.items()):
                            if not attr_k.startswith(f'{{{R_NS}}}'):
                                continue
                            rel_info = src_rels.get(attr_v)
                            if not rel_info:
                                continue
                            rtype, rtarget = rel_info
                            if rtype == IMG_REL_TYPE:
                                src_media_path = posixpath.normpath(
                                    posixpath.join(posixpath.dirname(src_slide_path), rtarget)
                                )
                                data = sc.read_bytes(src_media_path)
                                digest = hashlib.sha256(data).hexdigest()
                                if digest not in media_by_hash:
                                    ext = posixpath.splitext(src_media_path)[1].lower() or '.png'
                                    while True:
                                        cand = f'ppt/media/pre_inject_{media_counter}{ext}'
                                        media_counter += 1
                                        if cand not in existing_names and cand not in new_media_files:
                                            break
                                    media_by_hash[digest] = cand
                                    new_media_files[cand] = data
                                    _ensure_content_type(ct_root, ext)
                                    ct_modified = True
                                dst_media_path = media_by_hash[digest]
                                rel_target = posixpath.relpath(dst_media_path, posixpath.dirname(dst_slide_path))
                                if rel_target in slide_target_to_rid:
                                    new_rid = slide_target_to_rid[rel_target]
                                else:
                                    new_rid = _next_rid(dst_rels_root)
                                    ET.SubElement(
                                        dst_rels_root,
                                        f'{{{PKG_REL_NS}}}Relationship',
                                        {'Id': new_rid, 'Type': IMG_REL_TYPE, 'Target': rel_target},
                                    )
                                    slide_target_to_rid[rel_target] = new_rid
                                    rels_modified = True
                                node.attrib[attr_k] = new_rid
                            else:
                                # Remove non-image editor refs that could dangle
                                del node.attrib[attr_k]

                    next_id = _reassign_ids(el, next_id)
                    cnv = _top_cnvpr(el)
                    if cnv is not None:
                        cnv.attrib['name'] = pre_name(src_key, key[1], key[2])
                    dst_sp_tree.append(el)
                    injected_total += 1

                modified_slides[dst_slide_path] = _serialize_slide(dst_root)
                if rels_modified:
                    ET.register_namespace('', PKG_REL_NS)
                    modified_rels[dst_rels_path] = ET.tostring(
                        dst_rels_root, encoding='utf-8', xml_declaration=True
                    )

            ct_bytes = None
            if ct_modified:
                ET.register_namespace('', CT_NS)
                ct_bytes = ET.tostring(ct_root, encoding='utf-8', xml_declaration=True)

            with zipfile.ZipFile(tmp_pptx, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
                written: set[str] = set()
                for info in zin.infolist():
                    name = info.filename
                    if name in modified_slides:
                        zout.writestr(name, modified_slides[name])
                    elif name in modified_rels:
                        zout.writestr(name, modified_rels[name])
                    elif name == '[Content_Types].xml' and ct_bytes is not None:
                        zout.writestr(name, ct_bytes)
                    else:
                        zout.writestr(info, zin.read(name))
                    written.add(name)
                for rname, rbytes in modified_rels.items():
                    if rname not in written:
                        zout.writestr(rname, rbytes)
                        written.add(rname)
                for mname, mbytes in new_media_files.items():
                    if mname not in written:
                        zout.writestr(mname, mbytes)
                        written.add(mname)
    finally:
        for sc in src_caches.values():
            sc.close()

    tmp_pptx.replace(target_pptx)
    return injected_total


def find_preinjected(slide, src_key: str, src_page: int, shape_id: int):
    """Locate a pre-injected prototype shape on a PowerPoint COM slide, or None."""
    target = pre_name(src_key, src_page, shape_id)
    try:
        return slide.Shapes.Item(target)
    except Exception:
        return None


def clone_preinjected(slide, src_key: str, src_page: int, shape_id: int, fallback_deck=None, fallback_paste=None):
    """Return a fresh clone of a pre-injected prototype via same-slide Duplicate() (zero clipboard).

    Falls back to legacy paste() ONLY if called outside render_plan's pre-injection pipeline.
    """
    proto = find_preinjected(slide, src_key, src_page, shape_id)
    if proto is not None:
        return proto.Duplicate().Item(1)
    if fallback_deck is not None and fallback_paste is not None:
        from native import by_id
        return fallback_paste(slide, by_id(fallback_deck.Slides.Item(src_page), shape_id))
    raise KeyError(f'Missing pre-injected prototype {pre_name(src_key, src_page, shape_id)} on slide {slide.SlideIndex}')


def cleanup_preinjected(slide) -> int:
    """Delete all temporary __PRE__* prototype shapes remaining on a slide."""
    removed = 0
    for sh in list(slide.Shapes):
        try:
            if str(sh.Name).startswith(PRE_PREFIX):
                sh.Delete()
                removed += 1
        except Exception:
            pass
    return removed
