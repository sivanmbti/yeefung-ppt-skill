"""Fill the same chart shells and embedded workbook without python-pptx or XlsxWriter."""
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import io
import json
from lxml import etree as E
from native_charts import A, C, P, chart_box, xml

S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def workbook(parts, spec):
    sheet = E.fromstring(parts['xl/worksheets/sheet1.xml'].encode())
    data = sheet.find(S+'sheetData')
    cats, rows = spec['categories'], spec['series']
    end = 'BC'[len(rows)-1]+str(len(cats)+1)
    sheet.find(S+'dimension').set('ref','A1:'+end)
    strings = E.Element(S+'sst',nsmap={None:S[1:-1]})
    index = {}
    def cell(row, address, value):
        node = E.SubElement(row,S+'c',r=address)
        if isinstance(value,str):
            node.set('t','s')
            if value not in index:
                index[value] = len(index)
                E.SubElement(E.SubElement(strings,S+'si'),S+'t').text = value
            value = index[value]
        E.SubElement(node,S+'v').text = str(value)
    header = E.SubElement(data,S+'row',r='1')
    for col, series in zip('BC',rows):
        cell(header,col+'1',series['name'])
    for i, category in enumerate(cats,2):
        row = E.SubElement(data,S+'row',r=str(i))
        cell(row,'A'+str(i),category)
        for col, series in zip('BC',rows):
            cell(row,col+str(i),series['values'][i-2])
    strings.set('count',str(len(cats)+len(rows)))
    strings.set('uniqueCount',str(len(index)))
    buf = io.BytesIO()
    with ZipFile(buf,'w',ZIP_DEFLATED) as z:
        for key in ('[Content_Types].xml','_rels/.rels','xl/_rels/workbook.xml.rels','xl/workbook.xml','xl/styles.xml'):
            z.writestr(key,parts[key])
        z.writestr('xl/worksheets/sheet1.xml',xml(sheet))
        z.writestr('xl/sharedStrings.xml',xml(strings))
    return buf.getvalue()


def create_from_parts(block, role):
    parts = json.loads((Path(__file__).resolve().parents[1]/'templates/chart-parts.json').read_text('utf8'))
    spec = block['chart']
    frame = E.fromstring(parts['frame'].encode())
    x,y,w,h = [str(v*9525) for v in chart_box(block)]
    frame.find(P+'xfrm/'+A+'off').attrib.update({'x':x,'y':y})
    frame.find(P+'xfrm/'+A+'ext').attrib.update({'cx':w,'cy':h})
    key = role[6:]+('-table' if spec.get('showTable') else '')
    chart = E.fromstring(parts[key].encode())
    cats, rows = spec['categories'], spec['series']
    values = [v for row in rows for v in row['values']]
    decimals = max(max(0,-Decimal(str(v)).normalize().as_tuple().exponent) for v in values)
    fmt = '#,##0'+('.'+'0'*decimals if decimals else '')
    legend = chart.find('.//'+C+'legend')
    if legend is not None and len(rows)==1 and role!='chart-doughnut':
        legend.getparent().remove(legend)
    for label in chart.findall('.//'+C+'dLbls/'+C+'numFmt'):
        label.set('formatCode',fmt+('"%"' if spec['unit']=='%' else ''))
    scaling = chart.find('.//'+C+'valAx/'+C+'scaling')
    if scaling is not None:
        for bound in list(scaling):
            if bound.tag in (C+'min',C+'max'):scaling.remove(bound)
        if '_axis' in block:
            low,high = block['_axis']
            E.SubElement(scaling,C+'max',val=str(high))
            E.SubElement(scaling,C+'min',val=str(low))
        elif min(values)>=0:
            E.SubElement(scaling,C+'min',val='0')
    for i, series in enumerate(chart.findall('.//'+C+'ser')):
        if i>=len(rows):
            series.getparent().remove(series)
            continue
        for extra in series.findall(C+'dPt')[len(cats):]:
            series.remove(extra)
        col = 'BC'[i]
        last = len(cats)+1
        for name, ref, data in [('tx',f'${col}$1',[rows[i]['name']]),
                                ('cat',f'$A$2:$A${last}',cats),
                                ('val',f'${col}$2:${col}${last}',rows[i]['values'])]:
            field = series.find(C+name)
            field.find('.//'+C+'f').text = 'Sheet1!'+ref
            cache = field.find('.//'+C+('numCache' if name=='val' else 'strCache'))
            if name=='val':E.SubElement(cache,C+'formatCode').text = fmt
            E.SubElement(cache,C+'ptCount',val=str(len(data)))
            for j, value in enumerate(data):
                E.SubElement(E.SubElement(cache,C+'pt',idx=str(j)),C+'v').text = str(value)
    return frame, chart, workbook(parts, spec)

