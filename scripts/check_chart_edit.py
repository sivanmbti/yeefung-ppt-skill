"""Read-only post-edit check for a YeeFung chart against approved page data."""
import argparse
import json
from pathlib import Path
from zipfile import ZipFile

from inspect_deck import inspect
from native_charts import ET, select, verify, require, side_text


def check(path, number, block):
    pages = inspect(path)
    require(1 <= number <= len(pages), '页码超出范围')
    page = pages[number-1]
    require(not page['hidden'], '图表页已隐藏')
    require(not block.get('photos'), '含图片的图表需使用原生成流程核对素材')
    role = select(block)
    with ZipFile(path) as z:
        part = page['part']
        root = ET.fromstring(z.read(part), ET.XMLParser(resolve_entities=False, no_network=True))
        issues = []
        try:
            verify(z, part, root, block, role)
        except ValueError as exc:
            issues.append(str(exc))
        if block.get('aside'):
            fields = {}
            for shape in root.findall('./{*}cSld/{*}spTree/{*}sp'):
                off = shape.find('./{*}spPr/{*}xfrm/{*}off')
                if off is None or int(off.get('x')) < 819*9525:
                    continue
                y = round(int(off.get('y'))/9525)
                text = ''.join(t.text or '' for t in shape.iter('{*}t'))
                fields.setdefault(y, []).append(text)
            for key, y, value in zip(('指标','数值','单位','说明'), (340,406,414,476), side_text(block)):
                if fields.get(y) != [value]:
                    issues.append('图表侧栏'+key+'不符或位置变化')
    title = block.get('title')
    if not title or title not in page['text']:
        issues.append('图表标题与更新后的预期结论不符')
    require(not issues, '；'.join(issues))
    spec = block['chart']
    caption = spec['measure']+'（'+spec['unit']+'）'
    require(any(t.startswith(caption) for t in page['text']), '图表指标或单位不一致')
    return dict(page=number, title=title, chart=role, dataChecked=True, rendered=False)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx')
    parser.add_argument('page', type=int)
    parser.add_argument('expected', type=Path, help='更新后的单页 JSON，含 title 和 chart')
    args = parser.parse_args()
    expected = json.loads(args.expected.read_text('utf-8-sig'))
    print(json.dumps(check(args.pptx, args.page, expected), ensure_ascii=False))
