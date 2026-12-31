"""Read an existing deck locally. Never edit it or export its embedded images."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from pptx.package import Package
from pptx.enum.shapes import MSO_SHAPE_TYPE



def nearby(shape,labels):
    # Only compare siblings: a group can use its own coordinate system.
    if not shape.width or not shape.height:
        return []
    candidates=[]
    for label in labels:
        if not label.width or not label.height:
            continue
        horizontal=min(shape.left+shape.width,label.left+label.width)-max(shape.left,label.left)
        if horizontal<.55*min(shape.width,label.width) or label.width>1.65*shape.width:
            continue
        below=label.top-shape.top-shape.height
        above=shape.top-label.top-label.height
        gap=max(below,above)
        if not 0<=gap<=.22*shape.height:
            continue
        candidates.append((gap,dict(id=label.shape_id,position='below' if below>=0 else 'above',
                                    text=label.text.strip())))
    return [item for _,item in sorted(candidates,key=lambda pair:pair[0])[:2]]


def pictures(shapes, parents=()):
    labels=[s for s in shapes if s.has_text_frame and 0<len(s.text.strip())<=96]
    for shape in shapes:
        ids = parents + (shape.shape_id,)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from pictures(shape.shapes, ids)
        elif shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            info = dict(shapePath=ids, name=shape.name, captionCandidates=nearby(shape,labels))
            try:
                image = shape.image
                info['sha256'] = sha256(image.blob).hexdigest()
                info['sourcePixels'] = image.size
                info['frameRatio'] = round(shape.width / shape.height, 3) if shape.height else None
                info['cropped'] = any((shape.crop_left, shape.crop_right, shape.crop_top, shape.crop_bottom))
            except (ValueError, KeyError, AttributeError, OSError, NotImplementedError):
                info['review'] = '图片信息不可读，须查看原页'
            yield info


def main():
    from anthropic.slide_text import slide_text
    parser = argparse.ArgumentParser()
    parser.add_argument('deck', type=Path)
    parser.add_argument('--pages', type=int, nargs='+')
    args = parser.parse_args()
    deck = Package.open(str(args.deck)).main_document_part.presentation
    pages = args.pages or range(1, len(deck.slides) + 1)
    if any(n < 1 or n > len(deck.slides) for n in pages):
        parser.error('页码超出范围')
    for n in dict.fromkeys(pages):
        slide = deck.slides[n - 1]
        text, _, notes = slide_text(slide, n).partition('\n### Notes:\n')
        print(json.dumps(dict(file=args.deck.name, page=n, text=text.rstrip(),
                              notes=notes, pictures=list(pictures(slide.shapes))), ensure_ascii=False))


if __name__ == '__main__':
    main()
