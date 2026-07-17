from __future__ import annotations

import base64
import zipfile
from pathlib import Path

PNG_1X1 = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9ZQmcAAAAASUVORK5CYII="
)


def make_workbook(path: Path, *, dangerous_xml: bool = False) -> Path:
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
  <Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>
"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""
    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="0" codeName="ThisWorkbook"/>
  <bookViews><workbookView activeTab="0"/></bookViews>
  <sheets>
    <sheet name="Input" sheetId="1" r:id="rId1"/>
    <sheet name="Calc" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="TaxRate">Input!$E$2</definedName>
  </definedNames>
  <calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="0"/>
</workbook>
"""
    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>
"""
    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts>
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"""
    shared_strings = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6">
  <si><t>Quantity</t></si>
  <si><t>Price</t></si>
  <si><r><rPr><b/></rPr><t>Amount</t></r></si>
  <si><t>Date</t></si>
  <si><t>Tax rate</t></si>
  <si><t>Double amount</t></si>
</sst>
"""
    sheet1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:XFD1048576"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <cols><col min="1" max="5" width="14" customWidth="1"/></cols>
  <sheetData>
    <row r="1" customFormat="1" s="0">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1" t="s"><v>2</v></c>
      <c r="D1" t="s"><v>3</v></c>
      <c r="E1" t="s"><v>4</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>2</v></c>
      <c r="B2"><v>5</v></c>
      <c r="C2"><f>A2*B2</f><v>10</v></c>
      <c r="D2" s="1"><v>45292</v></c>
      <c r="E2"><v>0.1</v></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells>
  <conditionalFormatting sqref="C2:C100">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>100</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="decimal" operator="between" allowBlank="0" showErrorMessage="1" sqref="A2:A100">
      <formula1>0</formula1><formula2>1000</formula2>
    </dataValidation>
  </dataValidations>
  <hyperlinks><hyperlink ref="A1" r:id="rId2" display="Reference"/></hyperlinks>
  <autoFilter ref="A1:E2"/>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
  <drawing r:id="rId3"/>
</worksheet>
"""
    if dangerous_xml:
        sheet1 = sheet1.replace(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<?xml version="1.0"?><!DOCTYPE worksheet [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>',
        )
    sheet1_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/reference" TargetMode="External"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>
"""
    sheet2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B1"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>5</v></c>
      <c r="B1"><f>'Input'!C2*2</f><v>20</v></c>
    </row>
  </sheetData>
</worksheet>
"""
    table1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="InputTable" displayName="InputTable" ref="A1:E2" headerRowCount="1">
  <autoFilter ref="A1:E2"/>
  <tableColumns count="5">
    <tableColumn id="1" name="Quantity"/>
    <tableColumn id="2" name="Price"/>
    <tableColumn id="3" name="Amount"><calculatedColumnFormula>A2*B2</calculatedColumnFormula></tableColumn>
    <tableColumn id="4" name="Date"/>
    <tableColumn id="5" name="Tax rate"/>
  </tableColumns>
</table>
"""
    comments = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Analyst</author></authors>
  <commentList><comment ref="A2" authorId="0"><text><r><t>Enter quantity</t></r></text></comment></commentList>
</comments>
"""
    drawing = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>6</xdr:col><xdr:row>1</xdr:row></xdr:from>
    <xdr:to><xdr:col>12</xdr:col><xdr:row>15</xdr:row></xdr:to>
    <xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>6</xdr:col><xdr:row>17</xdr:row></xdr:from>
    <xdr:ext cx="100" cy="100"/>
    <xdr:pic><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill></xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>
"""
    drawing_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>
"""
    chart = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:p><a:r><a:t>Amount chart</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:cat><c:strRef><c:f>Input!$A$2:$A$2</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>2</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Input!$C$2:$C$2</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>10</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>
"""

    parts: dict[str, bytes | str] = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": root_rels,
        "xl/workbook.xml": workbook,
        "xl/_rels/workbook.xml.rels": workbook_rels,
        "xl/styles.xml": styles,
        "xl/sharedStrings.xml": shared_strings,
        "xl/worksheets/sheet1.xml": sheet1,
        "xl/worksheets/_rels/sheet1.xml.rels": sheet1_rels,
        "xl/worksheets/sheet2.xml": sheet2,
        "xl/tables/table1.xml": table1,
        "xl/comments1.xml": comments,
        "xl/drawings/drawing1.xml": drawing,
        "xl/drawings/_rels/drawing1.xml.rels": drawing_rels,
        "xl/charts/chart1.xml": chart,
        "xl/media/image1.png": PNG_1X1,
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content.encode("utf-8") if isinstance(content, str) else content)
    return path


def make_drawing_chart_workbook(path: Path, *, chart_point_count: int = 27) -> Path:
    """Create a focused fixture for rich drawings, SmartArt, and chart caches.

    Keep this separate from :func:`make_workbook`: the base fixture is reused by
    most of the suite, while these parts intentionally add several anchors and
    enough cached chart points to exercise bounded compatibility projections.
    """

    if chart_point_count <= 26:
        raise ValueError("chart_point_count must be greater than 26")

    base = path.with_name(path.stem + "-drawing-chart-base.xlsx")
    make_workbook(base)
    with zipfile.ZipFile(base) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    base.unlink()

    def text(name: str) -> str:
        return parts[name].decode("utf-8")

    def put(name: str, value: str | bytes) -> None:
        parts[name] = value.encode("utf-8") if isinstance(value, str) else value

    content_types = text("[Content_Types].xml").replace(
        "</Types>",
        """  <Override PartName="/xl/diagrams/data1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>
  <Override PartName="/xl/diagrams/layout1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"/>
  <Override PartName="/xl/diagrams/quickStyle1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"/>
  <Override PartName="/xl/diagrams/colors1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"/>
</Types>""",
    )
    put("[Content_Types].xml", content_types)

    rich_drawing_anchors = """  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>14</xdr:col><xdr:row>1</xdr:row></xdr:from>
    <xdr:ext cx="1200000" cy="500000"/>
    <xdr:sp>
      <xdr:nvSpPr>
        <xdr:cNvPr id="10" name="Review Text Box" descr="Standalone review callout"/>
        <xdr:cNvSpPr txBox="1"/><xdr:nvPr/>
      </xdr:nvSpPr>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
      <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p>
        <a:r><a:t xml:space="preserve">Review </a:t></a:r><a:r><a:t>required</a:t></a:r>
      </a:p></xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>14</xdr:col><xdr:row>4</xdr:row></xdr:from>
    <xdr:to><xdr:col>20</xdr:col><xdr:row>12</xdr:row></xdr:to>
    <xdr:grpSp>
      <xdr:nvGrpSpPr>
        <xdr:cNvPr id="11" name="Approval Group"/><xdr:cNvGrpSpPr/><xdr:nvPr/>
      </xdr:nvGrpSpPr>
      <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1200000" cy="500000"/><a:chOff x="0" y="0"/><a:chExt cx="1200000" cy="500000"/></a:xfrm></xdr:grpSpPr>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="12" name="Draft Step"/><xdr:cNvSpPr/><xdr:nvPr/></xdr:nvSpPr>
        <xdr:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></xdr:spPr>
        <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Draft</a:t></a:r></a:p></xdr:txBody>
      </xdr:sp>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="13" name="Approved Step"/><xdr:cNvSpPr/><xdr:nvPr/></xdr:nvSpPr>
        <xdr:spPr><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></xdr:spPr>
        <xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Approved</a:t></a:r></a:p></xdr:txBody>
      </xdr:sp>
    </xdr:grpSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>14</xdr:col><xdr:row>14</xdr:row></xdr:from>
    <xdr:ext cx="2000000" cy="1000000"/>
    <xdr:graphicFrame>
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="14" name="Approval SmartArt"/><xdr:cNvGraphicFramePr/><xdr:nvPr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
        <dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
                    r:dm="rId3" r:lo="rId4" r:qs="rId5" r:cs="rId6"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
"""
    drawing = text("xl/drawings/drawing1.xml").replace(
        "</xdr:wsDr>",
        rich_drawing_anchors + "</xdr:wsDr>",
    )
    put("xl/drawings/drawing1.xml", drawing)

    drawing_rels = text("xl/drawings/_rels/drawing1.xml.rels").replace(
        "</Relationships>",
        """  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout" Target="../diagrams/layout1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle" Target="../diagrams/quickStyle1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors" Target="../diagrams/colors1.xml"/>
</Relationships>""",
    )
    put("xl/drawings/_rels/drawing1.xml.rels", drawing_rels)

    put(
        "xl/diagrams/data1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="doc-1" type="doc"><dgm:prSet/></dgm:pt>
    <dgm:pt modelId="node-plan" type="node"><dgm:prSet/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="node-approve" type="node"><dgm:prSet/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Approve</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn modelId="cxn-plan" type="parOf" srcId="doc-1" destId="node-plan" srcOrd="0" destOrd="0"/>
    <dgm:cxn modelId="cxn-approve" type="parOf" srcId="doc-1" destId="node-approve" srcOrd="1" destOrd="0"/>
  </dgm:cxnLst>
</dgm:dataModel>""",
    )
    put(
        "xl/diagrams/layout1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="urn:fixture:approval-layout">
  <dgm:title val="Fixture Approval Process"/><dgm:desc val="Synthetic SmartArt layout"/>
</dgm:layoutDef>""",
    )
    put(
        "xl/diagrams/quickStyle1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="urn:fixture:approval-style">
  <dgm:title val="Fixture Style"/><dgm:desc val="Synthetic SmartArt style"/>
</dgm:styleDef>""",
    )
    put(
        "xl/diagrams/colors1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" uniqueId="urn:fixture:approval-colors">
  <dgm:title val="Fixture Colors"/><dgm:desc val="Synthetic SmartArt colors"/>
</dgm:colorsDef>""",
    )

    year_points = "".join(
        f'<c:pt idx="{index}"><c:v>FY{2026 + index:04d}</c:v></c:pt>'
        for index in range(chart_point_count)
    )
    period_points = "".join(
        f'<c:pt idx="{index}"><c:v>Period {index + 1:02d}</c:v></c:pt>'
        for index in range(chart_point_count)
    )
    numeric_points = "".join(
        f'<c:pt idx="{index}"><c:v>{"1.2300E+04" if index == chart_point_count - 1 else f"{1000 + index}.00"}</c:v></c:pt>'
        for index in range(chart_point_count)
    )
    last_row = chart_point_count + 1
    chart = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:strRef><c:f>Input!$D$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Rich cache chart</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>
    <c:plotArea><c:barChart><c:ser>
      <c:idx val="0"/><c:order val="0"/><c:tx><c:v>Revenue</c:v></c:tx>
      <c:cat><c:multiLvlStrRef><c:f>Input!$A$2:$B${last_row}</c:f>
        <c:multiLvlStrCache><c:ptCount val="{chart_point_count}"/>
          <c:lvl>{year_points}</c:lvl><c:lvl>{period_points}</c:lvl>
        </c:multiLvlStrCache>
      </c:multiLvlStrRef></c:cat>
      <c:val><c:numRef><c:f>Input!$C$2:$C${last_row}</c:f>
        <c:numCache><c:formatCode>0.0000</c:formatCode><c:ptCount val="{chart_point_count}"/>{numeric_points}</c:numCache>
      </c:numRef></c:val>
    </c:ser></c:barChart></c:plotArea>
  </c:chart>
</c:chartSpace>
"""
    put("xl/charts/chart1.xml", chart)

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return path


def make_duplicate_package(path: Path) -> Path:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>")
        archive.writestr("[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'/>")
    return path


def make_advanced_workbook(path: Path, *, multiplier: int = 2) -> Path:
    """Create a small workbook containing v0.2 OOXML features.

    The document is intentionally synthetic but relationship-complete enough
    to exercise shared formulas, structured references, effective styles,
    threaded comments, sparklines, pivots, query tables, connections, and
    external-link metadata.
    """

    base = path.with_name(path.stem + "-base.xlsx")
    make_workbook(base)
    with zipfile.ZipFile(base) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    base.unlink()

    def text(name: str) -> str:
        return parts[name].decode("utf-8")

    def put(name: str, value: str | bytes) -> None:
        parts[name] = value.encode("utf-8") if isinstance(value, str) else value

    content_types = text("[Content_Types].xml").replace(
        "</Types>",
        """  <Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>
  <Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>
  <Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>
  <Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>
  <Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>""",
    )
    put("[Content_Types].xml", content_types)

    workbook = text("xl/workbook.xml").replace(
        "  <calcPr",
        """  <pivotCaches><pivotCache cacheId="1" r:id="rId7"/></pivotCaches>
  <calcPr""",
    )
    put("xl/workbook.xml", workbook)

    workbook_rels = text("xl/_rels/workbook.xml.rels").replace(
        "</Relationships>",
        """  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/>
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>""",
    )
    put("xl/_rels/workbook.xml.rels", workbook_rels)

    put(
        "xl/theme/theme1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Advanced Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>
      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>
      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>""",
    )
    put(
        "xl/styles.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/><color theme="1"/></font>
    <font><b/><sz val="12"/><name val="Calibri"/><color theme="4" tint="0.2"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="5"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border/>
    <border><left style="thin"><color theme="5"/></left><right/><top/><bottom style="double"><color rgb="FF112233"/></bottom></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="1" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" wrapText="1"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFC000"/></patternFill></fill><font><b/><color theme="4"/></font></dxf></dxfs>
  <colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="FFFFFFFF"/><rgbColor rgb="FFFF0000"/><rgbColor rgb="FF00FF00"/><rgbColor rgb="FF0000FF"/><rgbColor rgb="FFFFFF00"/></indexedColors></colors>
</styleSheet>""",
    )

    sheet1 = text("xl/worksheets/sheet1.xml").replace('<c r="C2">', '<c r="C2" s="2">')
    sheet1 = sheet1.replace(
        "</worksheet>",
        """  <extLst><ext uri="{05C60535-1F16-4FD2-B633-F4F36F0B64E0}">
    <x14:sparklineGroups xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
      <x14:sparklineGroup type="column" displayEmptyCellsAs="zero"><x14:colorSeries rgb="FF4F81BD"/>
        <x14:sparklines><x14:sparkline><xm:f>Input!C2:C3</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines>
      </x14:sparklineGroup>
    </x14:sparklineGroups>
  </ext></extLst>
</worksheet>""",
    )
    put("xl/worksheets/sheet1.xml", sheet1)

    sheet1_rels = text("xl/worksheets/_rels/sheet1.xml.rels").replace(
        "</Relationships>",
        """  <Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/queryTable1.xml"/>
</Relationships>""",
    )
    put("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels)

    put(
        "xl/worksheets/sheet2.xml",
        f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:E3"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>5</v></c>
      <c r="B1"><f t="shared" si="0" ref="B1:B3">'Input'!C2*{multiplier}</f><v>{10 * multiplier}</v></c>
      <c r="C1"><f>SUM(InputTable[Amount])</f><v>10</v></c>
      <c r="D1"><f>B1+B2+B3</f><v>{60 * multiplier}</v></c>
      <c r="E1"><f>TaxRate*100</f><v>10</v></c>
    </row>
    <row r="2"><c r="B2"><f t="shared" si="0"/><v>{20 * multiplier}</v></c></row>
    <row r="3"><c r="B3"><f t="shared" si="0"/><v>{30 * multiplier}</v></c></row>
  </sheetData>
</worksheet>""",
    )

    put(
        "xl/persons/person.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <person displayName="Advanced Analyst" id="{{11111111-1111-1111-1111-111111111111}}" userId="analyst@example.com" providerId="AD"/>
</personList>""",
    )
    put(
        "xl/threadedComments/threadedComment1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <threadedComment ref="C2" id="{{22222222-2222-2222-2222-222222222222}}" personId="{{11111111-1111-1111-1111-111111111111}}" dT="2026-07-11T00:00:00Z"><text>Review the amount formula</text></threadedComment>
</ThreadedComments>""",
    )

    put(
        "xl/pivotCache/pivotCacheDefinition1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" recordCount="1" refreshOnLoad="1" saveData="1">
  <cacheSource type="worksheet"><worksheetSource ref="A1:E2" sheet="Input"/></cacheSource>
  <cacheFields count="2">
    <cacheField name="Quantity"><sharedItems containsInteger="1"><n v="2"/></sharedItems></cacheField>
    <cacheField name="Amount"><sharedItems containsNumber="1"><n v="10"/></sharedItems></cacheField>
  </cacheFields>
</pivotCacheDefinition>""",
    )
    put(
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>
</Relationships>""",
    )
    put(
        "xl/pivotCache/pivotCacheRecords1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1"><r><x v="0"/><n v="10"/></r></pivotCacheRecords>""",
    )
    put(
        "xl/pivotTables/pivotTable1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="AmountPivot" cacheId="1" dataCaption="Values">
  <location ref="G1:H4" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>
  <pivotFields count="2"><pivotField axis="axisRow"><items count="1"><item x="0"/></items></pivotField><pivotField dataField="1"/></pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <dataFields count="1"><dataField name="Sum of Amount" fld="1" subtotal="sum"/></dataFields>
</pivotTableDefinition>""",
    )

    put(
        "xl/connections.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1">
  <connection id="1" name="Power Query - Sales" description="Power Query sample" type="5" refreshOnLoad="1" savePassword="1">
    <dbPr connection="Provider=SQLNCLI;Data Source=server01;Initial Catalog=Sales;User ID=analyst;Password=topsecret" command="SELECT * FROM Sales" commandType="2"/>
  </connection>
</connections>""",
    )
    put(
        "xl/queryTables/queryTable1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="SalesQuery" connectionId="1" refreshOnLoad="1" backgroundRefresh="0">
  <queryTableRefresh nextId="3"><queryTableFields count="2"><queryTableField id="1" name="Quantity" tableColumnId="1"/><queryTableField id="2" name="Amount" tableColumnId="3"/></queryTableFields></queryTableRefresh>
</queryTable>""",
    )

    put(
        "xl/externalLinks/externalLink1.xml",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames><definedNames><definedName name="RemoteRate" refersTo="Rates!$A$1"/></definedNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="n"><v v="0.2"/></cell></row></sheetData></sheetDataSet></externalBook>
</externalLink>""",
    )
    put(
        "xl/externalLinks/_rels/externalLink1.xml.rels",
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="https://user:password@example.com/rates.xlsx?token=secret&amp;mode=full" TargetMode="External"/>
</Relationships>""",
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return path
