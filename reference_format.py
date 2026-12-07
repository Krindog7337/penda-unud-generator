"""Patch an existing reference.docx or create one from scratch if missing.

Usage:
  python reference_format.py [src_docx] [dst_docx]
  - 0 args: create or patch ./reference.docx in place
  - 1 arg : create or patch <src_docx> in place
  - 2 args: read <src_docx> (or Pandoc's default template if <src_docx> does
            not exist) and write the formatted template to <dst_docx>
"""

import io
import os
import re
import subprocess
import sys
import zipfile

TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
BORDER = lambda n: f'<w:{n} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'

# Styles applied whenever patching or generating a reference.docx
NEW_STYLES = {
    # Title: 14pt, Times New Roman, bold, centered, no indent
    "Title": f"""<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Author"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr>
<w:rPr>{TNR}<w:b/><w:bCs/><w:caps/><w:color w:val="000000"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>""",
    "Author": f"""<w:style w:type="paragraph" w:styleId="Author"><w:name w:val="Author"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr>{TNR}<w:sz w:val="24"/></w:rPr></w:style>""",
    # cell text inside tables: left aligned, no indent, single spacing
    "Compact": f"""<w:style w:type="paragraph" w:styleId="Compact"><w:name w:val="Compact"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr><w:rPr>{TNR}<w:sz w:val="20"/></w:rPr></w:style>""",
    # captions: regular weight (the label/number runs are bolded by the filter)
    "Caption": f"""<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="35"/><w:qFormat/>
<w:pPr><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr>{TNR}<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>""",
    # table caption: above the table, left aligned, stays with the table
    "TableCaption": f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="TableCaption"><w:name w:val="Table Caption"/><w:basedOn w:val="Caption"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>""",
    # first paragraph after a table: 1.5 lines space before
    "AfterTable": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="AfterTable"><w:name w:val="After Table"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:spacing w:before="360" w:beforeLines="150"/></w:pPr></w:style>""",
    # inline `code` (pandoc uses the character style "Verbatim Char")
    "VerbatimChar": """<w:style w:type="character" w:customStyle="1" w:styleId="VerbatimChar"><w:name w:val="Verbatim Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="SourceCode"/>
<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>""",
    # ---- cover page
    "CoverText": f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="CoverText"><w:name w:val="Cover Text"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr>{TNR}<w:sz w:val="24"/><w:lang w:val="id-ID"/></w:rPr></w:style>""",
    "CoverSmall": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="CoverSmall"><w:name w:val="Cover Small"/><w:basedOn w:val="CoverText"/><w:qFormat/>
<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>""",
    "CoverBold": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="CoverBold"><w:name w:val="Cover Bold"/><w:basedOn w:val="CoverText"/><w:qFormat/>
<w:rPr><w:b/><w:bCs/></w:rPr></w:style>""",
    "CoverName": f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="CoverName"><w:name w:val="Cover Name"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="left"/></w:pPr><w:rPr>{TNR}<w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>""",
    "CoverNim": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="CoverNim"><w:name w:val="Cover Nim"/><w:basedOn w:val="CoverName"/><w:qFormat/>
<w:pPr><w:jc w:val="right"/></w:pPr></w:style>""",
    # ---- Daftar Isi: dotted leader to the right margin (text width 7937 twips)
    "TOCHeading": f"""<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="0" w:after="240" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr><w:rPr>{TNR}<w:b/><w:bCs/><w:caps/><w:sz w:val="24"/></w:rPr></w:style>""",
    "TOC1": """<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/><w:uiPriority w:val="39"/>
<w:pPr><w:tabs><w:tab w:val="left" w:pos="567"/><w:tab w:val="right" w:leader="dot" w:pos="7937"/></w:tabs><w:spacing w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>""",
    "TOC2": """<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/><w:uiPriority w:val="39"/>
<w:pPr><w:tabs><w:tab w:val="left" w:pos="1247"/><w:tab w:val="right" w:leader="dot" w:pos="7937"/></w:tabs><w:spacing w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:left="567" w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>""",
    "TOC3": """<w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:autoRedefine/><w:uiPriority w:val="39"/>
<w:pPr><w:tabs><w:tab w:val="left" w:pos="2041"/><w:tab w:val="right" w:leader="dot" w:pos="7937"/></w:tabs><w:spacing w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:left="1247" w:firstLine="0"/><w:jc w:val="left"/></w:pPr></w:style>""",
    "FirstParagraph": """<w:style w:type="paragraph" w:styleId="FirstParagraph"><w:name w:val="First Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style>""",
    "BodyText": """<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style>""",
    "SourceCode": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="SourceCode"><w:name w:val="Source Code"/><w:basedOn w:val="Normal"/><w:link w:val="VerbatimChar"/>
<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="left"/><w:wordWrap w:val="off"/></w:pPr>
<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="20"/></w:rPr></w:style>""",
    # unnumbered level-1 heading (e.g. `# DAFTAR PUSTAKA {-}`): same as Heading1 without number or indent
    "Heading1Unnumbered": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="Heading1Unnumbered"><w:name w:val="Heading 1 Unnumbered"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr><w:ind w:left="0" w:hanging="0"/></w:pPr></w:style>""",
    # alignment variants of the unnumbered heading: `# DAFTAR PUSTAKA {- .center}` / `{- .left}`
    "Heading1UnnumberedCenter": """<w:style w:type="paragraph" w:customStyle="1" w:styleId="Heading1UnnumberedCenter"><w:name w:val="Heading 1 Unnumbered Center"/><w:basedOn w:val="Heading1Unnumbered"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:jc w:val="center"/></w:pPr></w:style>""",
    # real TABLE style (the old "Table" in the reference was a paragraph style): black single borders
    "Table": f"""<w:style w:type="table" w:customStyle="1" w:styleId="Table"><w:name w:val="Table"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="59"/>
<w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>{BORDER("top")}{BORDER("left")}{BORDER("bottom")}{BORDER("right")}{BORDER("insideH")}{BORDER("insideV")}</w:tblBorders>
<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/></w:rPr></w:tblStylePr></w:style>""",
}

# Base styles/layout/numbering used only when bootstrapping a brand-new reference.docx
BASE_STYLES = {
    "Normal": f"""<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>
<w:pPr><w:spacing w:after="0" w:line="360" w:lineRule="auto"/><w:ind w:firstLine="851"/><w:jc w:val="both"/></w:pPr>
<w:rPr>{TNR}<w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""",
    "TableNormal": """<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>
<w:tblPr><w:tblInd w:w="0" w:type="dxa"/>
<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>""",
    "Heading1": f"""<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Heading1Char"/><w:uiPriority w:val="9"/><w:qFormat/>
<w:pPr><w:keepNext/><w:keepLines/><w:numPr><w:numId w:val="1"/></w:numPr><w:ind w:left="851" w:hanging="851"/><w:outlineLvl w:val="0"/></w:pPr>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="32"/></w:rPr></w:style>""",
    "Heading2": f"""<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Heading2Char"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>
<w:pPr><w:keepNext/><w:keepLines/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="851" w:hanging="851"/><w:outlineLvl w:val="1"/></w:pPr>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="26"/></w:rPr></w:style>""",
    "Heading3": f"""<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:link w:val="Heading3Char"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/>
<w:pPr><w:keepNext/><w:keepLines/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:ind w:left="851" w:hanging="851"/><w:outlineLvl w:val="2"/></w:pPr>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""",
    "Heading1Char": f"""<w:style w:type="character" w:customStyle="1" w:styleId="Heading1Char"><w:name w:val="Heading 1 Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="Heading1"/><w:uiPriority w:val="9"/>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="32"/></w:rPr></w:style>""",
    "Heading2Char": f"""<w:style w:type="character" w:customStyle="1" w:styleId="Heading2Char"><w:name w:val="Heading 2 Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="Heading2"/><w:uiPriority w:val="9"/>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="26"/></w:rPr></w:style>""",
    "Heading3Char": f"""<w:style w:type="character" w:customStyle="1" w:styleId="Heading3Char"><w:name w:val="Heading 3 Char"/><w:basedOn w:val="DefaultParagraphFont"/><w:link w:val="Heading3"/><w:uiPriority w:val="9"/>
<w:rPr>{TNR}<w:b/><w:bCs/><w:color w:val="000000"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""",
}

# A4 (21cm x 29.7cm), margins: top 4cm, left 4cm, right 3cm, bottom 3cm
BASE_SECT_PR = (
    '<w:sectPr>'
    '<w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268" w:header="709" w:footer="709" w:gutter="0"/>'
    '<w:cols w:space="708"/>'
    '<w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr>'
    '</w:sectPr>'
)

# Multilevel heading numbering (1., 1.1, 1.1.1, ...) mapped to numId=1
HEADING_ABSTRACT_NUM = """<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl>
<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="576" w:hanging="576"/></w:pPr></w:lvl>
<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading3"/><w:lvlText w:val="%1.%2.%3"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl>
<w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading4"/><w:lvlText w:val="%1.%2.%3.%4"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="864" w:hanging="864"/></w:pPr></w:lvl>
<w:lvl w:ilvl="4"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading5"/><w:lvlText w:val="%1.%2.%3.%4.%5"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1008" w:hanging="1008"/></w:pPr></w:lvl>
<w:lvl w:ilvl="5"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading6"/><w:lvlText w:val="%1.%2.%3.%4.%5.%6"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1152" w:hanging="1152"/></w:pPr></w:lvl>
<w:lvl w:ilvl="6"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading7"/><w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1296" w:hanging="1296"/></w:pPr></w:lvl>
<w:lvl w:ilvl="7"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading8"/><w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="1440"/></w:pPr></w:lvl>
<w:lvl w:ilvl="8"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading9"/><w:lvlText w:val="%1.%2.%3.%4.%5.%6.%7.%8.%9"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1584" w:hanging="1584"/></w:pPr></w:lvl>
</w:abstractNum>""".replace("\n", "")

HEADING_NUM = '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'


def apply_styles(styles_xml: str, style_map: dict[str, str]) -> str:
    for sid, xml in style_map.items():
        pat = re.compile(r'<w:style\b[^>]*w:styleId="%s"[^>]*>.*?</w:style>' % sid, re.S)
        xml = xml.replace("\n", "")
        styles_xml, n = pat.subn(lambda m: xml, styles_xml)
        if n == 0:
            styles_xml = styles_xml.replace("</w:styles>", xml + "</w:styles>")
    return styles_xml


def bootstrap_base_docx() -> bytes:
    try:
        res = subprocess.run(
            ["pandoc", "--print-default-data-file", "reference.docx"],
            capture_output=True,
            check=True,
        )
        return res.stdout
    except FileNotFoundError as exc:
        raise SystemExit("Error: pandoc is required to generate a new reference.docx") from exc
    except subprocess.CalledProcessError as exc:
        err = exc.stderr.decode("utf8", errors="replace").strip()
        raise SystemExit(f"Error running pandoc --print-default-data-file: {err}") from exc


def patch_numbering(numbering_xml: str) -> str:
    if 'w:abstractNumId="0"' not in numbering_xml:
        if "<w:num " in numbering_xml:
            numbering_xml = numbering_xml.replace("<w:num ", HEADING_ABSTRACT_NUM + "<w:num ", 1)
        else:
            numbering_xml = numbering_xml.replace("</w:numbering>", HEADING_ABSTRACT_NUM + "</w:numbering>")
    if 'w:numId="1"' not in numbering_xml:
        numbering_xml = numbering_xml.replace("</w:numbering>", HEADING_NUM + "</w:numbering>")
    return numbering_xml


def patch_document_layout(doc_xml: str) -> str:
    return re.sub(r"<w:sectPr\b.*?</w:sectPr>", BASE_SECT_PR, doc_xml, count=1, flags=re.S)


def main() -> None:
    args = sys.argv[1:]
    if len(args) == 0:
        src = dst = "reference.docx"
    elif len(args) == 1:
        src = dst = args[0]
    elif len(args) == 2:
        src, dst = args
    else:
        raise SystemExit("Usage: python reference_format.py [src_docx] [dst_docx]")

    bootstrapping = not os.path.exists(src)
    if bootstrapping:
        zin = zipfile.ZipFile(io.BytesIO(bootstrap_base_docx()))
    else:
        with open(src, "rb") as f:
            zin = zipfile.ZipFile(io.BytesIO(f.read()))

    out_buf = io.BytesIO()
    with zin, zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                styles = data.decode("utf8")
                if bootstrapping:
                    styles = apply_styles(styles, BASE_STYLES)
                styles = apply_styles(styles, NEW_STYLES)
                data = styles.encode("utf8")
            elif bootstrapping and item.filename == "word/document.xml":
                data = patch_document_layout(data.decode("utf8")).encode("utf8")
            elif bootstrapping and item.filename == "word/numbering.xml":
                data = patch_numbering(data.decode("utf8")).encode("utf8")
            zout.writestr(item, data)

    dst_dir = os.path.dirname(os.path.abspath(dst))
    if dst_dir:
        os.makedirs(dst_dir, exist_ok=True)
    with open(dst, "wb") as f:
        f.write(out_buf.getvalue())
    print("created" if bootstrapping else "written", dst)


if __name__ == "__main__":
    main()
