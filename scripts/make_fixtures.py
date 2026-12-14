"""Generate small synthetic .pptx fixtures for the test suite (requires python-pptx).

    python scripts/make_fixtures.py

Writes test/fixtures/{charts,smartart_altcontent,shared_media}.pptx. The fixtures are committed, so
this only needs to run again when they change.
"""

import io
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "test" / "fixtures"
OUT.mkdir(parents=True, exist_ok=True)


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def charts():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    cats = ["Norte", "Centro", "Lisboa", "Sul"]

    def add(chart_type, series, legend=True, labels=False):
        slide = blank(prs)
        data = CategoryChartData()
        data.categories = cats
        for name, vals in series:
            data.add_series(name, vals)
        gf = slide.shapes.add_chart(chart_type, Inches(1), Inches(1), Inches(11), Inches(5.5), data)
        ch = gf.chart
        ch.has_legend = legend
        if legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
        if labels:
            plot = ch.plots[0]
            plot.has_data_labels = True
            plot.data_labels.show_value = True
        return ch

    two = [("2025", (12.5, 18.0, 30.2, 9.1)), ("2026", (14.0, 21.3, 27.8, 11.6))]
    add(XL_CHART_TYPE.COLUMN_CLUSTERED, two, labels=True)
    add(XL_CHART_TYPE.BAR_STACKED, two)
    add(XL_CHART_TYPE.LINE_MARKERS, two)
    add(XL_CHART_TYPE.PIE, [("Quota", (40, 25, 20, 15))], labels=True)
    add(XL_CHART_TYPE.DOUGHNUT, [("Quota", (40, 25, 20, 15))])
    add(XL_CHART_TYPE.AREA_STACKED, two)
    add(XL_CHART_TYPE.COLUMN_STACKED_100, two)

    slide = blank(prs)
    xy = XyChartData()
    s = xy.add_series("Medições")
    for x, y in [(1, 2.0), (2, 3.5), (3, 3.1), (4, 5.8), (5, 6.0)]:
        s.add_data_point(x, y)
    slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(1), Inches(1), Inches(11), Inches(5.5), xy)

    prs.save(OUT / "charts.pptx")


PNG_1x1_RED = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde"
    b"\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0\x00\x00\x03\x01\x01\x00\xc9\xfe\x92\xef\x00\x00\x00\x00IEND\xaeB`\x82"
)


def shared_media():
    prs = Presentation()
    for i in range(6):
        slide = blank(prs)
        slide.shapes.add_picture(io.BytesIO(PNG_1x1_RED), Inches(0.3), Inches(0.3), Inches(1), Inches(1))
        tb = slide.shapes.add_textbox(Inches(2), Inches(2), Inches(6), Inches(1))
        tb.text_frame.text = f"Slide {i + 1}"
    prs.save(OUT / "shared_media.pptx")


DIAGRAM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData"
DRAWING_REL = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"


def smartart_altcontent():
    """Slide 1: a SmartArt frame backed by a pre-laid-out drawing part.
    Slide 2: mc:AlternateContent whose Fallback (green) must win over Choice (red)."""
    prs = Presentation()
    s1 = blank(prs)
    s2 = blank(prs)
    s1.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(5), Inches(0.6)).text_frame.text = "SmartArt"
    s2.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(5), Inches(0.6)).text_frame.text = "AlternateContent"
    buf = io.BytesIO()
    prs.save(buf)

    zin = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    files = {n: zin.read(n) for n in zin.namelist()}

    a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    r = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

    def dsp_box(i, x, text):
        return (
            f'<dsp:sp modelId="{{0000000{i}-0000-0000-0000-000000000000}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>'
            f'<dsp:spPr><a:xfrm><a:off x="{x}" y="300000"/><a:ext cx="2000000" cy="1200000"/></a:xfrm>'
            f'<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></dsp:spPr>'
            f'<dsp:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef>'
            f'<a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>'
            f'<dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="pt-PT" sz="1800"/><a:t>{text}</a:t></a:r></a:p></dsp:txBody>'
            f'<dsp:txXfrm><a:off x="{x}" y="300000"/><a:ext cx="2000000" cy="1200000"/></dsp:txXfrm></dsp:sp>'
        )

    drawing = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" {a}>'
        '<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'
        + dsp_box(1, 0, "Planear")
        + dsp_box(2, 2400000, "Executar")
        + dsp_box(3, 4800000, "Rever")
        + "</dsp:spTree></dsp:drawing>"
    )
    data = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" {a} {r}>'
        "<dgm:ptLst/><dgm:cxnLst/><dgm:bg/><dgm:whole/>"
        '<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram">'
        '<dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId91" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/>'
        "</a:ext></dgm:extLst></dgm:dataModel>"
    )
    files["ppt/diagrams/data1.xml"] = data.encode()
    files["ppt/diagrams/drawing1.xml"] = drawing.encode()

    frame = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Diagram 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        '<p:xfrm><a:off x="1000000" y="1500000"/><a:ext cx="6800000" cy="1800000"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">'
        '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId90" r:lo="rId92" r:qs="rId93" r:cs="rId94"/>'
        "</a:graphicData></a:graphic></p:graphicFrame>"
    )
    s1_xml = files["ppt/slides/slide1.xml"].decode()
    files["ppt/slides/slide1.xml"] = s1_xml.replace("</p:spTree>", frame + "</p:spTree>").encode()
    rels = files["ppt/slides/_rels/slide1.xml.rels"].decode()
    rels = rels.replace(
        "</Relationships>",
        f'<Relationship Id="rId90" Type="{DIAGRAM_REL}" Target="../diagrams/data1.xml"/>'
        f'<Relationship Id="rId91" Type="{DRAWING_REL}" Target="../diagrams/drawing1.xml"/></Relationships>',
    )
    files["ppt/slides/_rels/slide1.xml.rels"] = rels.encode()

    def sp(name, color, y):
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{80 + y}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="1000000" y="{1500000 + y * 100000}"/><a:ext cx="3000000" cy="1500000"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></p:spPr></p:sp>'
        )

    alt = (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        '<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">'
        + sp("Choice", "FF0000", 1)
        + "</mc:Choice><mc:Fallback>"
        + sp("Fallback", "00B050", 2)
        + "</mc:Fallback></mc:AlternateContent>"
    )
    s2_xml = files["ppt/slides/slide2.xml"].decode()
    files["ppt/slides/slide2.xml"] = s2_xml.replace("</p:spTree>", alt + "</p:spTree>").encode()

    ct = files["[Content_Types].xml"].decode()
    ct = ct.replace(
        "</Types>",
        '<Override PartName="/ppt/diagrams/data1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>'
        '<Override PartName="/ppt/diagrams/drawing1.xml" ContentType="application/vnd.ms-office.drawingml.diagramDrawing+xml"/></Types>',
    )
    files["[Content_Types].xml"] = ct.encode()

    with zipfile.ZipFile(OUT / "smartart_altcontent.pptx", "w", zipfile.ZIP_DEFLATED) as zout:
        for name in ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]:
            zout.writestr(name, files[name])


if __name__ == "__main__":
    charts()
    shared_media()
    smartart_altcontent()
    for f in sorted(OUT.glob("*.pptx")):
        print(f"{f.relative_to(ROOT)}  {f.stat().st_size} bytes")
