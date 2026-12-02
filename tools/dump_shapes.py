"""导出 pptx 每页的形状清单：类型 / 位置 / 尺寸 / 文本，便于设计跨页 morph 配对。"""
import zipfile
import re
import sys
import xml.etree.ElementTree as ET

NS = {
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
}

EMU = 914400


def shape_text(sp):
    return ''.join(t.text or '' for t in sp.iter(f"{{{NS['a']}}}t"))


def walk(tree_el, parent, depth, out):
    for child in tree_el:
        tag = child.tag.split('}')[-1]
        if tag not in ('sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'):
            continue
        nv = child.find('.//p:cNvPr', NS)
        name = nv.get('name') if nv is not None else ''
        sid = nv.get('id') if nv is not None else ''
        xfrm = child.find('.//a:xfrm', NS)
        pos = size = ''
        if xfrm is not None:
            off = xfrm.find('a:off', NS)
            ext = xfrm.find('a:ext', NS)
            if off is not None:
                pos = f"({int(off.get('x'))/EMU:.2f},{int(off.get('y'))/EMU:.2f})"
            if ext is not None:
                size = f"{int(ext.get('cx'))/EMU:.2f}x{int(ext.get('cy'))/EMU:.2f}"
        txt = shape_text(child).replace('\n', ' / ')[:52]
        fill = ''
        sf = child.find('.//a:solidFill/a:srgbClr', NS)
        if sf is not None:
            fill = '#' + sf.get('val')
        out.append((depth, tag, sid, name, pos, size, fill, txt))
        if tag == 'grpSp':
            walk(child, child, depth + 1, out)


def main(path):
    z = zipfile.ZipFile(path)
    slides = sorted(
        (n for n in z.namelist() if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)),
        key=lambda n: int(re.search(r'(\d+)', n.split('/')[-1]).group(1)),
    )
    for n in slides:
        idx = int(re.search(r'slide(\d+)\.xml', n).group(1))
        root = ET.fromstring(z.read(n))
        tree = root.find('.//p:cSld/p:spTree', NS)
        out = []
        walk(tree, tree, 0, out)
        print(f'===== slide{idx}  shapes={len(out)} =====')
        for depth, tag, sid, name, pos, size, fill, txt in out:
            print(f'  {"  " * depth}[{tag}] id={sid} {pos} {size} {fill} | {txt}')


if __name__ == '__main__':
    main(sys.argv[1])
