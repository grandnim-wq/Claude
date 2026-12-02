"""PPTX 슬라이드별 텍스트 추출. 사용법: python3 pptx_text.py <파일.pptx>"""
import sys

from pptx import Presentation


def shape_text(shape):
    out = []
    if shape.has_text_frame:
        t = shape.text_frame.text.strip()
        if t:
            out.append(t)
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            out.append(" | ".join(c.text.strip() for c in row.cells))
    if shape.shape_type == 6:  # group
        for s in shape.shapes:
            out.extend(shape_text(s))
    return out


def main(path):
    prs = Presentation(path)
    for i, slide in enumerate(prs.slides, 1):
        print(f"\n===== 슬라이드 {i} =====")
        for shape in slide.shapes:
            for t in shape_text(shape):
                print(t)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("사용법: python3 pptx_text.py <파일.pptx>")
    main(sys.argv[1])
