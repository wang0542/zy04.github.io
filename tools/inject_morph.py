"""
给 PPTX 注入「平滑」(Morph) 转场，并为跨页视觉元素设置同名 shape（带 !! 前缀），
让 PowerPoint 的 Morph 能把它们识别为同一个对象，从而产生丝滑的形变过渡。

Morph 转场的 OOXML（PowerPoint 2016+）：
  <mc:AlternateContent>
    <mc:Choice Requires="p159">
      <p:transition spd="slow" p14:dur="...">
        <p159:morph option="byObject"/>
      </p:transition>
    </mc:Choice>
    <mc:Fallback>
      <p:transition spd="slow"><p:fade/></p:transition>
    </mc:Fallback>
  </mc:AlternateContent>

注意：
  - p14 命名空间：http://schemas.microsoft.com/office/powerpoint/2010/main
  - p159 命名空间：http://schemas.microsoft.com/office/powerpoint/2015/09/main
  - 元素必须放在 <p:sld> 内、</p:cSld> 之后（p:transition 位于 timing 之前）
"""
import os
import re
import shutil
import sys
import zipfile

NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
NS_P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
NS_P159 = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main'

EMU = 914400


# ---------------------------------------------------------------- 形状识别规则
# 每个规则： (规则名, 判定函数)  -> 赋给该形状的 name
# name 以 "!!" 开头，PowerPoint Morph 会优先按名字配对。

def _text_of(fragment):
    return ''.join(re.findall(r'<a:t>(.*?)</a:t>', fragment, re.S))


def _fill_of(fragment):
    m = re.search(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', fragment)
    return m.group(1).upper() if m else ''


def _geom_of(fragment):
    """返回 (x, y, cx, cy)，单位 inch。"""
    m = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', fragment)
    if not m:
        m = re.search(r'<a:xfrm[^>]*>\s*<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', fragment)
    if not m:
        return None
    return tuple(int(v) / EMU for v in m.groups())


def rule_kicker(frag, txt, fill, geom):
    """眉题：CASE 0X · ... 红字小标签，位于顶部 y≈0.62, 字号小"""
    return txt.startswith('CASE ') and fill == 'D8232A' and geom and geom[1] < 0.8


def rule_title(frag, txt, fill, geom):
    """页面主标题：位于 y≈0.93 的大字黑/白字"""
    return geom and abs(geom[1] - 0.93) < 0.06 and geom[2] > 2.5 and fill in ('111111', 'F5F3EF')


def rule_pageno(frag, txt, fill, geom):
    """右上角页码（仅正文页顶部那一个，目录页条目里的页码不参与配对）"""
    return bool(re.fullmatch(r'P\.\d{2}', txt.strip())) and geom and geom[0] > 11.5 and geom[1] < 0.8


def rule_accent(frag, txt, fill, geom):
    """左上角红色短装饰条（跨页 morph 锚点）"""
    return (fill == 'D8232A' and not txt and geom
            and 0.3 < geom[2] < 0.6 and geom[3] < 0.08 and geom[1] < 1.2)


def rule_footrule(frag, txt, fill, geom):
    """页尾 1px 细线（贯通内容区宽）"""
    return not txt and geom and geom[2] > 11 and geom[3] < 0.03 and geom[1] > 6.8


def rule_foottext(frag, txt, fill, geom):
    """页尾来源文字"""
    return bool(txt) and geom and geom[1] > 6.95 and geom[3] < 0.3 and geom[0] < 1.0


def rule_conclusion(frag, txt, fill, geom):
    """红色满底结论条（形状本身）"""
    return fill == 'D8232A' and not txt and geom and geom[3] > 0.3 and geom[2] > 3


RULES = [
    ('!!accent', rule_accent),
    ('!!kicker', rule_kicker),
    ('!!title', rule_title),
    ('!!pageno', rule_pageno),
    ('!!footrule', rule_footrule),
    ('!!foottext', rule_foottext),
    ('!!conclusion', rule_conclusion),
]


# ---------------------------------------------------------------- 形状切分
SHAPE_RE = re.compile(
    r'<p:(sp|pic|graphicFrame|cxnSp)\b.*?</p:\1>', re.S)


def assign_names(slide_xml):
    """给 slide 里的形状加 name，返回修改后的 xml。"""
    def repl(m):
        frag = m.group(0)
        txt = _text_of(frag)
        fill = _fill_of(frag)
        geom = _geom_of(frag)
        for name, rule in RULES:
            try:
                if rule(frag, txt, fill, geom):
                    # 已有 name 的（自动生成）覆盖
                    frag2 = re.sub(r'(<p:cNvPr id="\d+") name="[^"]*"',
                                   r'\1 name="%s"' % name, frag, count=1)
                    if frag2 != frag:
                        return frag2
            except Exception:
                pass
        return frag

    return SHAPE_RE.sub(repl, slide_xml)


# ---------------------------------------------------------------- morph 转场
def build_transition(duration_ms=1200, speed='slow'):
    return (
        '<mc:AlternateContent xmlns:mc="{mc}" xmlns:p14="{p14}" xmlns:p159="{p159}">'
        '<mc:Choice xmlns:p159="{p159}" Requires="p159">'
        '<p:transition xmlns:p14="{p14}" spd="{spd}" p14:dur="{dur}" advClick="1">'
        '<p159:morph option="byObject"/>'
        '</p:transition>'
        '</mc:Choice>'
        '<mc:Fallback>'
        '<p:transition xmlns:p14="{p14}" spd="{spd}" p14:dur="{dur}" advClick="1">'
        '<p:fade/>'
        '</p:transition>'
        '</mc:Fallback>'
        '</mc:AlternateContent>'
    ).format(mc=NS_MC, p14=NS_P14, p159=NS_P159, spd=speed, dur=duration_ms)


def inject_transition(slide_xml, duration_ms=1200):
    """在 </p:cSld> 之后插入 transition 元素。"""
    if 'p:transition' in slide_xml:
        return slide_xml
    trans = build_transition(duration_ms)
    idx = slide_xml.find('</p:cSld>')
    if idx < 0:
        return slide_xml
    end = idx + len('</p:cSld>')
    return slide_xml[:end] + trans + slide_xml[end:]


# ---------------------------------------------------------------- 主流程
def process(pptx_path, duration_ms=1200, work_dir=None):
    src = os.path.abspath(pptx_path)
    tmp = os.path.abspath(pptx_path + '.tmp')
    work = work_dir or os.path.join(os.path.dirname(src), '.morph_build')
    if os.path.isdir(work):
        shutil.rmtree(work)
    os.makedirs(work, exist_ok=True)

    with zipfile.ZipFile(src) as z:
        z.extractall(work)
        names = z.namelist()

    slide_names = sorted(
        [n for n in names if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)],
        key=lambda n: int(re.search(r'slide(\d+)', n).group(1)))

    changed = 0
    for n in slide_names:
        p = os.path.join(work, n.replace('/', os.sep))
        with open(p, 'r', encoding='utf-8') as f:
            xml = f.read()
        xml = assign_names(xml)
        xml = inject_transition(xml, duration_ms)
        with open(p, 'w', encoding='utf-8') as f:
            f.write(xml)
        changed += 1

    # 重新打包
    if os.path.exists(tmp):
        os.remove(tmp)
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        # [Content_Types].xml 必须第一个
        zo.write(os.path.join(work, '[Content_Types].xml'), '[Content_Types].xml')
        for root, _, files in os.walk(work):
            for fn in files:
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, work).replace(os.sep, '/')
                if rel == '[Content_Types].xml':
                    continue
                zo.write(full, rel)

    shutil.move(tmp, src)
    shutil.rmtree(work, ignore_errors=True)
    return changed


if __name__ == '__main__':
    path = sys.argv[1]
    dur = int(sys.argv[2]) if len(sys.argv) > 2 else 1200
    n = process(path, dur)
    print('morph transition injected into %d slides (dur=%dms)' % (n, dur))
