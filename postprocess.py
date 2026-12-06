"""Fix list indents in the pandoc output (pandoc ignores the reference doc for these).
Usage: python postprocess.py laporan.docx
Every list level gets: number/bullet at the margin of its level, text 1.5 cm further (hanging).
"""
import re, sys, zipfile, shutil, os

HANG = 851                                    # 1.5 cm in twips
path = sys.argv[1]
tmp = path + ".tmp"

def fix_abstract(m):
    block = m.group(0)
    if int(m.group(1)) < 990 or "<w:pStyle" in block:   # 0-5 = heading numbering from the reference
        return block
    def fix_lvl(lm):
        lvl = int(lm.group(1))
        left = HANG * (lvl + 1)
        return re.sub(r'<w:ind [^>]*/>', f'<w:ind w:left="{left}" w:hanging="{HANG}"/>', lm.group(0))
    return re.sub(r'<w:lvl w:ilvl="(\d+)".*?</w:lvl>', fix_lvl, block, flags=re.S)

with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/numbering.xml":
            xml = data.decode("utf8")
            xml = re.sub(r'<w:abstractNum [^>]*w:abstractNumId="(\d+)".*?</w:abstractNum>',
                         fix_abstract, xml, flags=re.S)
            data = xml.encode("utf8")
        zout.writestr(item, data)
shutil.move(tmp, path)
print("lists fixed in", path)
