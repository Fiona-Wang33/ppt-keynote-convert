"""Inspect slides, normalize native PPTX text boxes or run Keynote on macOS."""
import argparse, json, subprocess, sys, zipfile, re
from pathlib import Path
from xml.etree import ElementTree as ET

def inspect(src):
    with zipfile.ZipFile(src) as z:
        if 'ppt/presentation.xml' in z.namelist():
            doc = ET.fromstring(z.read('ppt/presentation.xml'))
            size = doc.find('{*}sldSz')
            w,h = (int(size.get(a))/12700 for a in ('cx','cy'))
            n = len(doc.find('{*}sldIdLst'))
            kind = 'pptx'
        else:
            from keynote_parser.codec import IWAFile
            doc = IWAFile.from_buffer(z.read('Index/Document.iwa'))
            show = next(o for c in doc.chunks for a in c.archives for o in a.objects
                        if o.DESCRIPTOR.name == 'ShowArchive')
            w,h = show.size.width,show.size.height
            nodes={a.header.identifier:a.objects[0] for c in doc.chunks for a in c.archives if a.objects and a.objects[0].DESCRIPTOR.name=="SlideNodeArchive"}
            def count(tree):
                return sum(1+count(nodes[k.identifier].children) for k in tree)
            n = count(show.slideTree.slides)
            kind = 'key'
    return dict(format=kind, slides=n, pt=[w,h], cm=[round(v*2.54/72,4) for v in (w,h)], ratio=w/h)

def prepare(src,dst):
    from lxml import etree as E
    a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    count = 0
    with zipfile.ZipFile(src) as z:
        if 'ppt/presentation.xml' not in z.namelist():
            raise ValueError('Expected PPTX')
        if any(f.startswith('_xmlsignatures/') for f in z.namelist()):
            raise ValueError('Signed presentation: preparing a copy would invalidate signatures')
        with zipfile.ZipFile(dst,'x',zipfile.ZIP_DEFLATED) as out:
            for f in z.namelist():
                b = z.read(f)
                if re.fullmatch(r'ppt/slides/slide[0-9]+[.]xml', f):
                    root = E.fromstring(b,E.XMLParser(resolve_entities=False,no_network=True))
                    changed = False
                    for sp in root.findall('.//{*}sp'):
                        tx = sp.find('{*}txBody')
                        if tx is None or not any(t.text for t in tx.iter(a+'t')):
                            continue
                        body = tx.find(a+'bodyPr')
                        if body is None:
                            body = E.Element(a+'bodyPr')
                            tx.insert(0,body)
                        body.set('wrap','none')
                        for child in list(body):
                            if child.tag in [a+k for k in ('noAutofit','normAutofit','spAutoFit')]:
                                body.remove(child)
                        body.insert(int(body.find(a+'prstTxWarp') is not None), E.Element(a+'spAutoFit'))
                        count += 1
                        changed = True
                    if changed:
                        b = E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
                out.writestr(f,b)
    return dict(text_boxes=count,**inspect(dst))

MAC = """
on run argv
    set src to POSIX file (item 1 of argv) as alias
    set dst to POSIX file (item 2 of argv)
    with timeout of 1200 seconds
        tell application "Keynote"
            set deck to open src
            set n to count of slides of deck
            if item 3 of argv is "key" then
                save deck in dst
            else
                export deck to dst as Microsoft PowerPoint
            end if
            return n
        end tell
    end timeout
end run
"""

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('action',choices=['inspect','prepare','native'])
    ap.add_argument('source',type=Path)
    ap.add_argument('target',type=Path,nargs='?')
    ap.add_argument('--confirmed-original-ratio',action='store_true')
    args=ap.parse_args()
    src=args.source.resolve(strict=True)
    if args.action=='inspect':
        return inspect(src)
    if not args.confirmed_original_ratio or not args.target:
        ap.error('Confirm original aspect ratio with the user first and supply a new target.')
    dst=args.target.resolve()
    if dst.exists() or dst.is_symlink():
        ap.error('Target already exists')
    if args.action=='prepare':
        if src.suffix.lower()!='.pptx' or dst.suffix.lower()!='.pptx':
            ap.error('prepare requires two .pptx paths')
        return prepare(src,dst)
    if sys.platform!='darwin':
        ap.error('native needs macOS and Keynote')
    if (src.suffix.lower(),dst.suffix.lower()) not in [('.pptx','.key'),('.ppt','.key'),('.key','.pptx')]:
        ap.error('Expected PPT(X) to KEY or KEY to PPTX')
    p=subprocess.run(['osascript','-',str(src),str(dst),dst.suffix[1:].lower()],
                     input=MAC,text=True,check=True,stdout=subprocess.PIPE)
    if not dst.exists():
        raise RuntimeError('No output from Keynote')
    return dict(source_slides=p.stdout.strip(),target=str(dst))
if __name__=='__main__':
    print(json.dumps(main(),ensure_ascii=False))

