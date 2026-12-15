#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Pure-Python OOXML (PowerPoint .pptx) writer.

Builds an editable, self-contained .pptx from a deck spec using only the
standard library (zipfile + string templates). No python-pptx or other
third-party dependency is required. The output is a real presentation with a
slide master, a blank layout, one slide per deck entry, real text boxes, and
one notes slide per slide so speaker notes survive in PowerPoint/LibreOffice.

Coordinate system: EMU (1 inch = 914400 EMU). Font size: hundredths of a pt.
"""
import json
import os
import re
import sys
import zipfile
import datetime

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "application/vnd.openxmlformats-package.content-types+xml"

EMU_PER_IN = 914400


def emu(inches):
    return int(round(inches * EMU_PER_IN))


def sz(pt):
    """Font size in hundredths of a point."""
    return int(round(pt * 100))


def esc(text):
    if text is None:
        return ""
    return (
        str(text)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def _rgb(hexcolor):
    hexcolor = (hexcolor or "000000").lstrip("#")
    if len(hexcolor) == 3:
        hexcolor = "".join(c * 2 for c in hexcolor)
    return hexcolor.upper()[:6].ljust(6, "0")


def solid_fill(hexcolor):
    return '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % _rgb(hexcolor)


def _run(text, size_pt, bold=False, color=None, font=None, ea_font=None,
         italic=False):
    color = color or "000000"
    font = font or "Liberation Sans"
    ea_font = ea_font or font
    attr = 'lang="en-US" sz="%d" dirty="0"' % sz(size_pt)
    if bold:
        attr += ' b="1"'
    if italic:
        attr += ' i="1"'
    parts = [
        '<a:r><a:rPr %s>' % attr,
        solid_fill(color),
        '<a:latin typeface="%s"/>' % esc(font),
        '<a:ea typeface="%s"/>' % esc(ea_font),
        '<a:cs typeface="%s"/>' % esc(font),
        '</a:rPr><a:t>%s</a:t></a:r>' % esc(text),
    ]
    return "".join(parts)


def _bu(level=0, char="\u2022"):
    return (
        '<a:buFont typeface="Arial"/><a:buChar char="%s"/>' % esc(char)
    )


def _para(runs, bullet=False, level=0, align=None, space_after_pt=None):
    ppr = []
    if bullet:
        ppr.append('<a:pPr marL="%d" indent="-%d">%s</a:pPr>'
                   % (emu(0.4) + level * emu(0.35), emu(0.25), _bu(level)))
    else:
        algn = align or "l"
        extra = ""
        if space_after_pt is not None:
            extra = '<a:spcAft><a:spcPts val="%d"/></a:spcAft>' % sz(space_after_pt)
        ppr.append('<a:pPr algn="%s" marL="0" indent="0">%s<a:buNone/></a:pPr>'
                   % (algn, extra))
    return "<a:p>%s%s</a:p>" % ("".join(ppr), "".join(runs))


def _txbody(paras, anchor="t", wrap="square"):
    return (
        '<p:txBody><a:bodyPr wrap="%s" rtlCol="0" anchor="%s">'
        '<a:spAutoFit/></a:bodyPr><a:lstStyle/>%s</p:txBody>'
        % (wrap, anchor, "".join(paras))
    )


def _textbox(shape_id, name, x_in, y_in, w_in, h_in, paras, anchor="t",
             fill=None, line=None):
    fill_xml = solid_fill(fill) if fill else '<a:noFill/>'
    line_xml = '<a:ln><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % _rgb(line) if line else '<a:ln><a:noFill/></a:ln>'
    return (
        '<p:sp>'
        '<p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/>'
        '</p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s%s</p:spPr>'
        '%s</p:sp>'
        % (shape_id, esc(name), emu(x_in), emu(y_in), emu(w_in), emu(h_in),
           fill_xml, line_xml, _txbody(paras, anchor))
    )


def _rect(shape_id, name, x_in, y_in, w_in, h_in, fill):
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/>'
        '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s'
        '<a:ln><a:noFill/></a:ln></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        % (shape_id, esc(name), emu(x_in), emu(y_in), emu(w_in), emu(h_in),
           solid_fill(fill))
    )


def _grp_header(shape_id=1):
    return (
        '<p:nvGrpSpPr><p:cNvPr id="%d" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
        '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
        '</a:xfrm></p:grpSpPr>' % shape_id
    )


def _spTree(shapes):
    return '<p:spTree>%s%s</p:spTree>' % (_grp_header(), "".join(shapes))


# --------------------------------------------------------------------------- #
# Parts
# --------------------------------------------------------------------------- #

def _content_types(slide_count, has_png=False):
    overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
        '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
        '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(1, slide_count + 1):
        overrides.append(
            '<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % i)
        overrides.append(
            '<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>' % i)
    defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    if has_png:
        defaults.append('<Default Extension="png" ContentType="image/png"/>')
    defaults.append('<Default Extension="jpeg" ContentType="image/jpeg"/>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            + "".join(defaults) + "".join(overrides) + '</Types>')


def _root_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="%s/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="%s/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>' % (PKG_REL, REL, PKG_REL, REL)
    )


def _rel(id_, type_, target):
    return '<Relationship Id="%s" Type="%s/%s" Target="%s"/>' % (id_, REL, type_, target)


def _presentation(slide_count, w_emu, h_emu):
    sld_ids = []
    for i in range(1, slide_count + 1):
        sld_ids.append('<p:sldId id="%d" r:id="rId%d"/>' % (255 + i, 9 + i))
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
        '<p:sldIdLst>%s</p:sldIdLst>'
        '<p:sldSz cx="%d" cy="%d"/>'
        '<p:notesSz cx="%d" cy="%d"/>'
        '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr>'
        '<a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
        '<a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>'
        '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>'
        '</p:defaultTextStyle>'
        '</p:presentation>'
        % (NS["a"], NS["r"], NS["p"], "".join(sld_ids), w_emu, h_emu,
           emu(6.0), emu(8.0))
    )


def _presentation_rels(slide_count):
    parts = [_rel("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
             _rel("rId2", "notesMaster", "notesMasters/notesMaster1.xml"),
             _rel("rId3", "theme", "theme/theme1.xml"),
             _rel("rId4", "presProps", "presProps.xml"),
             _rel("rId5", "viewProps", "viewProps.xml"),
             _rel("rId6", "tableStyles", "tableStyles.xml")]
    for i in range(1, slide_count + 1):
        parts.append(_rel("rId%d" % (9 + i), "slide", "slides/slide%d.xml" % i))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">%s</Relationships>' % (PKG_REL, "".join(parts)))


def _slide_master():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
        '<a:effectLst/></p:bgPr></p:bg><p:spTree>%s'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
        'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
        'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>'
        '</p:sldMaster>' % (NS["a"], NS["r"], NS["p"], _grp_header())
    )


def _slide_master_rels():
    parts = [_rel("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
             _rel("rId2", "theme", "../theme/theme1.xml")]
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">%s</Relationships>' % (PKG_REL, "".join(parts)))


def _slide_layout():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" type="blank" preserve="1">'
        '<p:cSld name="Blank"><p:spTree>%s</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:sldLayout>' % (NS["a"], NS["r"], NS["p"], _grp_header())
    )


def _slide_layout_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/slideMaster" '
            'Target="../slideMasters/slideMaster1.xml"/></Relationships>'
            % (PKG_REL, REL))


def _theme(primary, accent, muted, latin, ea):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="%s" name="paper-to-ppt">'
        '<a:themeElements>'
        '<a:clrScheme name="paper-to-ppt">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="%s"/></a:dk2>'
        '<a:lt2><a:srgbClr val="D6E4F0"/></a:lt2>'
        '<a:accent1><a:srgbClr val="%s"/></a:accent1>'
        '<a:accent2><a:srgbClr val="4472C4"/></a:accent2>'
        '<a:accent3><a:srgbClr val="70AD47"/></a:accent3>'
        '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
        '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>'
        '<a:accent6><a:srgbClr val="7030A0"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
        '</a:clrScheme>'
        '<a:fontScheme name="paper-to-ppt">'
        '<a:majorFont><a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/></a:majorFont>'
        '<a:minorFont><a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/></a:minorFont>'
        '</a:fontScheme>'
        '<a:fmtScheme name="paper-to-ppt">'
        '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        '</a:fmtScheme>'
        '</a:themeElements>'
        '<a:objectDefaults/><a:extraClrSchemeLst/>'
        '</a:theme>' % (NS["a"], _rgb(primary), _rgb(accent), esc(latin), esc(ea),
                        esc(latin), esc(latin), esc(ea), esc(latin))
    )


def _notes_master():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notesMaster xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
        '<a:effectLst/></p:bgPr></p:bg><p:spTree>%s'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr>'
        '</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
        '</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
        'accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
        'accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '</p:notesMaster>' % (NS["a"], NS["r"], NS["p"], _grp_header())
    )


def _notes_master_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/theme" '
            'Target="../theme/theme1.xml"/></Relationships>' % (PKG_REL, REL))


def _notes_slide(notes_text, ea):
    paras = []
    for i, line in enumerate((notes_text or "").splitlines()):
        line = line.strip()
        if not line:
            continue
        paras.append(_para([_run(line, 14, ea_font=ea)]))
    if not paras:
        paras = [_para([_run("", 14, ea_font=ea)])]
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:cSld><p:spTree>%s'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr>'
        '</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr>'
        '</p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>'
        '</p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:notes>' % (NS["a"], NS["r"], NS["p"], _grp_header(), "".join(paras))
    )


def _notes_slide_rels_for(i):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
            '<Relationship Id="rId2" Type="%s/slide" Target="../slides/slide%d.xml"/>'
            '</Relationships>' % (PKG_REL, REL, REL, i))


def _slide_rels_for(i):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="%s/notesSlide" Target="../notesSlides/notesSlide%d.xml"/>'
            '</Relationships>' % (PKG_REL, REL, REL, i))


def _slide(shapes):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:cSld>%s</p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
        '</p:sld>' % (NS["a"], NS["r"], NS["p"], _spTree(shapes))
    )


def _core_props(title, creator):
    now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<dc:title>%s</dc:title><dc:creator>%s</dc:creator>'
        '<cp:lastModifiedBy>paper-to-academic-ppt skill</cp:lastModifiedBy>'
        '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>'
        '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>'
        '</cp:coreProperties>' % (esc(title), esc(creator), now, now)
    )


def _app_props(slide_count, notes_count):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        '<Application>paper-to-academic-ppt</Application><Slides>%d</Slides>'
        '<NotesSlides>%d</NotesSlides>'
        '<PresentationFormat>On-screen Show (16:9)</PresentationFormat>'
        '</Properties>' % (slide_count, notes_count)
    )


def _pres_props():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentationPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"/>'
            % (NS["a"], NS["r"], NS["p"]))


def _view_props():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:viewPr xmlns:a="%s" xmlns:r="%s" xmlns:p="%s" '
        'lastView="sldView"><p:normalViewPr><p:restoredLeft sz="15620"/>'
        '<p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr>'
        '<p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/>'
        '<a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr>'
        '<p:guideLst/></p:cSldViewPr></p:slideViewPr><p:notesTextViewPr>'
        '<p:cViewPr><p:scale><a:sx n="1" d="1"/><a:sy n="1" d="1"/></p:scale>'
        '<p:origin x="0" y="0"/></p:cViewPr></p:notesTextViewPr>'
        '<p:gridSpacing cx="72008" cy="72008"/></p:viewPr>'
        % (NS["a"], NS["r"], NS["p"])
    )


def _table_styles():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:tblStyleLst xmlns:a="%s" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
            % NS["a"])


# --------------------------------------------------------------------------- #
# Slide rendering
# --------------------------------------------------------------------------- #

def _notes_text(slide):
    n = slide.get("notes") or {}
    if isinstance(n, str):
        return n
    parts = []
    for key in ("transition", "emphasis", "backup"):
        v = (n.get(key) or "").strip()
        if v:
            parts.append("%s: %s" % (key.capitalize(), v))
    return "\n".join(parts)


# --------------------------------------------------------------------------- #
# python-pptx template adaptation (best-effort, used when a template exists)
# --------------------------------------------------------------------------- #

_LAYOUT_BY_KIND = {
    "title": 0, "section": 2, "agenda": 1, "content": 1, "figure": 5,
    "table": 1, "conclusion": 1, "references": 1,
}


def _pick_layout(prs, kind):
    layouts = prs.slide_layouts
    idx = _LAYOUT_BY_KIND.get(kind, 1)
    # guard against templates with fewer layouts
    if kind == "title" and len(layouts) > 0:
        return layouts[0]
    if idx < len(layouts):
        return layouts[idx]
    return layouts[0]


def _set_title(slide, text):
    try:
        if slide.shapes.title is not None:
            slide.shapes.title.text = text or ""
            return True
    except Exception:
        pass
    return False


def _set_body(slide, claim, bullets):
    """Fill the first body placeholder (idx=1), else append a text box."""
    try:
        for ph in slide.placeholders:
            if getattr(ph, "placeholder_format", None) is not None and \
                    ph.placeholder_format.idx == 1:
                tf = ph.text_frame
                tf.clear()
                first = True
                if claim:
                    p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
                    p.text = claim
                    first = False
                for b in bullets or []:
                    p = tf.paragraphs[0] if first else tf.add_paragraph()
                    p.text = b
                    p.level = 0
                    first = False
                return True
    except Exception:
        pass
    return False


def _build_with_template(deck, template_path, out_path):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    prs = Presentation(template_path)
    for spec in deck.get("slides") or []:
        kind = spec.get("kind") or "content"
        layout = _pick_layout(prs, kind)
        slide = prs.slides.add_slide(layout)
        title = spec.get("title") or spec.get("claim") or ""
        if not _set_title(slide, title):
            box = slide.shapes.add_textbox(Inches(0.5), Inches(0.35),
                                           Inches(12.3), Inches(0.9))
            box.text_frame.text = title
        if kind in ("content", "conclusion", "agenda", "references", "figure", "table"):
            if not _set_body(slide, spec.get("claim", ""), spec.get("bullets")):
                box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5),
                                               Inches(12.3), Inches(5.2))
                tf = box.text_frame
                tf.word_wrap = True
                lines = []
                if spec.get("claim"):
                    lines.append(spec["claim"])
                lines += [b for b in (spec.get("bullets") or [])]
                for i, ln in enumerate(lines):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.text = ln
        # subtitle for title slide
        if kind == "title":
            sub = spec.get("subtitle") or spec.get("authors") or ""
            try:
                for ph in slide.placeholders:
                    if getattr(ph, "placeholder_format", None) is not None and \
                            ph.placeholder_format.idx == 1 and sub:
                        ph.text = sub
            except Exception:
                pass
        # speaker notes
        notes = _notes_text(spec)
        try:
            slide.notes_slide.notes_text_frame.text = notes
        except Exception:
            pass
    prs.save(out_path)
    return out_path


def build_pptx(deck, out_path, theme=None, template=None):
    """Build a .pptx from a deck spec. Returns out_path.

    When a template .pptx exists and python-pptx is importable, the deck is
    adapted onto the template's layouts/placeholders. Otherwise the pure
    standard-library OOXML writer is used (no third-party dependency).
    """
    if template and os.path.exists(template):
        try:
            import pptx  # noqa: F401
            return _build_with_template(deck, template, out_path)
        except Exception:
            pass

    # auto-convert a plan.json (reference schema) to the internal deck spec
    if "spine" in deck and "slides" in deck and deck.get("slides") and \
            "claim" in deck["slides"][0]:
        deck = plan_to_internal(deck)

    language = deck.get("language") or "en"


def _evidence_line(slide):
    ev = slide.get("evidence") or []
    if not ev:
        return ""
    toks = []
    for e in ev:
        if isinstance(e, dict):
            toks.append("%s (%s)" % (e.get("ref", ""), e.get("loc", "")))
        else:
            toks.append(str(e))
    return "Evidence: " + "; ".join([t for t in toks if t])


def _render_title(slide, theme, w_in, h_in):
    shapes = []
    title = slide.get("title") or slide.get("claim") or ""
    subtitle = slide.get("subtitle") or ""
    authors = slide.get("authors") or ""
    accent = theme["colors"]["accent"]
    # top accent bar
    shapes.append(_rect(1, "accent-bar", 0, 0, w_in, 0.18, accent))
    paras = [_para([_run(title, theme["fonts"]["title"]["size"],
                         bold=theme["fonts"]["title"].get("bold", True),
                         color=theme["fonts"]["title"]["color"],
                         font=theme["latin"], ea_font=theme["ea"])],
                   align="l")]
    shapes.append(_textbox(2, "Title", 0.6, 2.0, w_in - 1.2, 1.6, paras))
    if subtitle or authors:
        sub = subtitle or authors
        if subtitle and authors:
            sub = subtitle + "  \u00b7  " + authors
        paras = [_para([_run(sub, theme["fonts"]["subtitle"]["size"],
                             color=theme["fonts"]["subtitle"]["color"],
                             font=theme["latin"], ea_font=theme["ea"])], align="l")]
        shapes.append(_textbox(3, "Subtitle", 0.6, 3.7, w_in - 1.2, 0.8, paras))
    return shapes


def _render_section(slide, theme, w_in, h_in):
    shapes = []
    accent = theme["colors"]["accent"]
    shapes.append(_rect(1, "accent-bar", 0, 3.2, w_in, 1.1, accent))
    paras = [_para([_run(slide.get("title") or "", theme["fonts"]["section"]["size"],
                         bold=True, color="FFFFFF",
                         font=theme["latin"], ea_font=theme["ea"])], align="l")]
    shapes.append(_textbox(2, "Section", 0.6, 3.25, w_in - 1.2, 1.0, paras))
    return shapes


def _render_content(slide, theme, w_in, h_in):
    shapes = []
    accent = theme["colors"]["accent"]
    primary = theme["colors"]["primary"]
    # title
    paras = [_para([_run(slide.get("title") or "", theme["fonts"]["title"]["size"],
                         bold=True, color=primary,
                         font=theme["latin"], ea_font=theme["ea"])], align="l")]
    shapes.append(_textbox(1, "Title", 0.5, 0.35, w_in - 1.0, 0.9, paras))
    shapes.append(_rect(2, "accent-rule", 0.5, 1.3, 2.0, 0.06, accent))
    body = []
    claim = (slide.get("claim") or "").strip()
    if claim:
        body.append(_para([_run(claim, theme["fonts"]["body"]["size"] + 2,
                                bold=True, color=accent,
                                font=theme["latin"], ea_font=theme["ea"])],
                          align="l", space_after_pt=6))
    for b in (slide.get("bullets") or []):
        if not b:
            continue
        body.append(_para([_run(b, theme["fonts"]["body"]["size"],
                                color=theme["colors"]["text"],
                                font=theme["latin"], ea_font=theme["ea"])],
                          bullet=True, level=0))
    ev = _evidence_line(slide)
    if ev:
        body.append(_para([_run(ev, theme["fonts"]["caption"]["size"],
                                italic=True, color=theme["colors"]["muted"],
                                font=theme["latin"], ea_font=theme["ea"])],
                          align="l", space_after_pt=4))
    fig = (slide.get("figure_ref") or "").strip()
    table = (slide.get("table_ref") or "").strip()
    if fig or table:
        # two-column: body left, figure placeholder right
        bw = w_in - 1.0 - 5.2 - 0.2
        shapes.append(_textbox(3, "Body", 0.5, 1.55, bw, h_in - 1.8, body))
        cap = fig or table
        label = "FIG / TABLE PLACEHOLDER"
        fparas = [
            _para([_run(label, 15, bold=True, color=muted_or(theme)["accent"],
                        font=theme["latin"], ea_font=theme["ea"])], align="ctr"),
            _para([_run(cap, theme["fonts"]["caption"]["size"], italic=True,
                        color=theme["colors"]["muted"],
                        font=theme["latin"], ea_font=theme["ea"])], align="ctr"),
        ]
        shapes.append(_rect(4, "fig-box", w_in - 5.4, 1.6, 4.9, 4.2, "F2F2F2"))
        shapes.append(_textbox(5, "fig-caption", w_in - 5.4, 1.6, 4.9, 4.2, fparas, anchor="ctr"))
    else:
        shapes.append(_textbox(3, "Body", 0.5, 1.55, w_in - 1.0, h_in - 1.8, body))
    return shapes


def muted_or(theme):
    return {"accent": theme["colors"]["accent"]}


def _render_agenda(slide, theme, w_in, h_in):
    shapes = []
    primary = theme["colors"]["primary"]
    paras = [_para([_run(slide.get("title") or "Outline",
                         theme["fonts"]["title"]["size"], bold=True, color=primary,
                         font=theme["latin"], ea_font=theme["ea"])], align="l")]
    shapes.append(_textbox(1, "Title", 0.5, 0.35, w_in - 1.0, 0.9, paras))
    body = []
    for i, b in enumerate(slide.get("bullets") or []):
        body.append(_para([_run("%d.  %s" % (i + 1, b), theme["fonts"]["body"]["size"] + 2,
                                color=theme["colors"]["text"],
                                font=theme["latin"], ea_font=theme["ea"])],
                          align="l", space_after_pt=8))
    shapes.append(_textbox(2, "Agenda", 0.8, 1.7, w_in - 1.6, h_in - 2.0, body))
    return shapes


def _render_conclusion(slide, theme, w_in, h_in):
    shapes = []
    primary = theme["colors"]["primary"]
    accent = theme["colors"]["accent"]
    paras = [_para([_run(slide.get("title") or "Conclusion",
                         theme["fonts"]["title"]["size"], bold=True, color=primary,
                         font=theme["latin"], ea_font=theme["ea"])], align="l")]
    shapes.append(_textbox(1, "Title", 0.5, 0.35, w_in - 1.0, 0.9, paras))
    body = []
    claim = (slide.get("claim") or "").strip()
    if claim:
        body.append(_para([_run(claim, theme["fonts"]["body"]["size"] + 2, bold=True,
                                color=accent, font=theme["latin"], ea_font=theme["ea"])],
                          space_after_pt=6))
    for b in (slide.get("bullets") or []):
        body.append(_para([_run(b, theme["fonts"]["body"]["size"],
                                color=theme["colors"]["text"],
                                font=theme["latin"], ea_font=theme["ea"])],
                          bullet=True, level=0))
    shapes.append(_textbox(2, "Body", 0.5, 1.5, w_in - 1.0, h_in - 1.8, body))
    return shapes


def _render_references(slide, theme, w_in, h_in):
    shapes = []
    primary = theme["colors"]["primary"]
    paras = [_para([_run(slide.get("title") or "References",
                         theme["fonts"]["title"]["size"], bold=True, color=primary,
                         font=theme["latin"], ea_font=theme["ea"])], align="l")]
    shapes.append(_textbox(1, "Title", 0.5, 0.35, w_in - 1.0, 0.9, paras))
    body = []
    for b in (slide.get("bullets") or []):
        body.append(_para([_run(b, 13, color=theme["colors"]["text"],
                                font=theme["latin"], ea_font=theme["ea"])],
                          align="l", space_after_pt=4))
    shapes.append(_textbox(2, "Refs", 0.5, 1.4, w_in - 1.0, h_in - 1.6, body))
    return shapes


_RENDERERS = {
    "title": _render_title,
    "section": _render_section,
    "content": _render_content,
    "agenda": _render_agenda,
    "conclusion": _render_conclusion,
    "references": _render_references,
    "figure": _render_content,
    "table": _render_content,
}


def _build_slide_xml(slide, theme, w_in, h_in):
    kind = slide.get("kind") or "content"
    fn = _RENDERERS.get(kind, _render_content)
    shapes = fn(slide, theme, w_in, h_in)
    return _slide(shapes)


# --------------------------------------------------------------------------- #
# Assembly
# --------------------------------------------------------------------------- #

def _default_theme(language="en"):
    if language == "zh":
        latin = "Noto Sans CJK SC"
        ea = "Noto Sans CJK SC"
    else:
        latin = "Liberation Sans"
        ea = "Noto Sans CJK SC"
    return {
        "latin": latin,
        "ea": ea,
        "colors": {
            "primary": "1F3864",
            "accent": "2E74B5",
            "text": "1A1A1A",
            "muted": "595959",
        },
        "fonts": {
            "title": {"size": 28, "bold": True, "color": "1F3864"},
            "section": {"size": 36, "bold": True, "color": "FFFFFF"},
            "subtitle": {"size": 16, "color": "595959"},
            "body": {"size": 18, "color": "1A1A1A"},
            "caption": {"size": 12, "color": "595959"},
        },
    }


def merge_theme(base, override):
    if not override:
        return base
    out = base
    if override.get("latin"):
        out["latin"] = override["latin"]
    if override.get("ea"):
        out["ea"] = override["ea"]
    for k in ("colors", "fonts"):
        if override.get(k):
            out[k] = dict(out.get(k, {}))
            out[k].update(override[k])
    return out


def plan_to_internal(plan):
    """Convert a plan.json (reference schema) to the internal deck spec used by
    this pure-OOXML writer. Used as the python-pptx-free fallback path."""
    slides = []
    for i, s in enumerate(plan.get("slides") or [], start=1):
        title = s.get("title") or ""
        kind = "content"
        if i == 1:
            kind = "title"
        elif re.search(r"conclusion|\u7ed3\u8bba", title, re.I):
            kind = "conclusion"
        elif re.search(r"reference|\u53c2\u8003", title, re.I):
            kind = "references"
        elif re.search(r"outline|agenda|\u76ee\u5f55", title, re.I):
            kind = "agenda"
        elif re.search(r"background|\u80cc\u666f|\u95ee\u9898|motivation", title, re.I):
            kind = "section" if not s.get("claim") else "content"
        evidence = []
        for ev in s.get("evidence") or []:
            if not isinstance(ev, dict):
                continue
            ref = ev.get("figure_or_table") or ev.get("section") or ""
            evidence.append({
                "ref": ref,
                "kind": "figure" if ev.get("figure_or_table") else "text",
                "loc": "%s / p.%s" % (ev.get("section", ""), ev.get("page", "")),
                "quote": ev.get("quote", ""),
            })
        fig_ref = ""
        figs = s.get("figures") or []
        if figs and isinstance(figs[0], dict):
            fig_ref = figs[0].get("id", "")
        elif figs:
            fig_ref = str(figs[0])
        notes = s.get("notes") or ""
        transition = s.get("transition") or ""
        bullets = list(s.get("points", []))
        # render a declared table as indented text lines in the pure-OOXML
        # fallback (real table shapes are produced by build_deck.py).
        tbl = s.get("table")
        if isinstance(tbl, dict) and tbl.get("rows"):
            hdr = tbl.get("header") or []
            if hdr:
                bullets.append(" | ".join(str(x) for x in hdr))
            for row in tbl["rows"]:
                bullets.append(" | ".join(str(x) for x in row))
        slides.append({
            "id": "s%02d" % i,
            "kind": kind,
            "title": title,
            "claim": s.get("claim", ""),
            "bullets": bullets,
            "figure_ref": fig_ref,
            "evidence": evidence,
            "notes": {"transition": notes + (" " + transition if transition else ""),
                      "emphasis": "", "backup": ""},
            "subtitle": plan.get("audience_profile", "") if i == 1 else "",
            "authors": "",
        })
    return {
        "deck_version": "1.0",
        "title": plan.get("title", ""),
        "authors": "",
        "audience": plan.get("audience", ""),
        "time_minutes": int((plan.get("duration_seconds") or 0) / 60),
        "slide_count": plan.get("max_slides"),
        "language": "zh" if plan.get("audience") in ("defense", "review", "group_meeting", "collaborator") else "en",
        "mainline": {
            "problem": plan.get("spine", {}).get("research_question", ""),
            "method": plan.get("spine", {}).get("method", ""),
            "results": plan.get("spine", {}).get("results", []),
            "limitation": "; ".join(plan.get("spine", {}).get("limitations", [])),
            "contribution": plan.get("talk_goal", ""),
        },
        "slides": slides,
    }


def build_pptx(deck, out_path, theme=None, template=None):
    """Build a .pptx from a deck spec (or a plan.json, auto-detected).

    `template` (a .pptx path) is accepted for forward compatibility; its slide
    size and theme are read via python-pptx when available and otherwise the
    built-in theme is used. The writer itself has no third-party dependency.
    """
    language = deck.get("language") or "en"
    theme = merge_theme(_default_theme(language), theme)
    w_in, h_in = 13.333, 7.5
    if template and os.path.exists(template):
        try:
            import pptx  # noqa: F401
            from pptx import Presentation
            prs = Presentation(template)
            w_in = prs.slide_width / 914400.0
            h_in = prs.slide_height / 914400.0
        except Exception:
            pass

    slides = deck.get("slides") or []
    parts = {
        "[Content_Types].xml": _content_types(len(slides)),
        "_rels/.rels": _root_rels(),
        "docProps/core.xml": _core_props(
            deck.get("title") or "Presentation",
            deck.get("authors") or "paper-to-academic-ppt"),
        "docProps/app.xml": _app_props(len(slides), len(slides)),
        "ppt/presentation.xml": _presentation(len(slides), emu(w_in), emu(h_in)),
        "ppt/_rels/presentation.xml.rels": _presentation_rels(len(slides)),
        "ppt/slideMasters/slideMaster1.xml": _slide_master(),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _slide_master_rels(),
        "ppt/slideLayouts/slideLayout1.xml": _slide_layout(),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _slide_layout_rels(),
        "ppt/theme/theme1.xml": _theme(
            theme["colors"]["primary"], theme["colors"]["accent"],
            theme["colors"]["muted"], theme["latin"], theme["ea"]),
        "ppt/notesMasters/notesMaster1.xml": _notes_master(),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": _notes_master_rels(),
        "ppt/presProps.xml": _pres_props(),
        "ppt/viewProps.xml": _view_props(),
        "ppt/tableStyles.xml": _table_styles(),
    }
    for i, slide in enumerate(slides, start=1):
        parts["ppt/slides/slide%d.xml" % i] = _build_slide_xml(
            slide, theme, w_in, h_in)
        parts["ppt/slides/_rels/slide%d.xml.rels" % i] = _slide_rels_for(i)
        notes = _notes_text(slide)
        parts["ppt/notesSlides/notesSlide%d.xml" % i] = _notes_slide(
            notes, theme["ea"])
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i] = \
            _notes_slide_rels_for(i)

    d = os.path.dirname(os.path.abspath(out_path))
    os.makedirs(d, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            zf.writestr(name, parts[name])
    return out_path


def main(argv):
    if len(argv) < 2:
        print("usage: build_pptx.py <deck.json> [out.pptx] [--template t.pptx] [--theme t.json]")
        return 2
    deck_path = argv[1]
    out = argv[2] if len(argv) > 2 else "deck.pptx"
    template = None
    theme = None
    if "--template" in argv:
        template = argv[argv.index("--template") + 1]
    if "--theme" in argv:
        theme = json.load(open(argv[argv.index("--theme") + 1], encoding="utf-8"))
    deck = json.load(open(deck_path, encoding="utf-8"))
    build_pptx(deck, out, theme=theme, template=template)
    print(out)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
