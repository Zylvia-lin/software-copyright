"""按固定50条非空源代码行分页，不足60页全部、超过60页取前后30页；默认带行号并自适应填满 A4 版面。"""
import argparse
import hashlib
import json
import unicodedata
from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


def wrapped(text: str, columns: int = 88) -> list[str]:
    """仅显示换行，不删字符；全角字符按两个显示列计算。"""
    result, line, width = [], '', 0
    for char in text.expandtabs(4):
        size = 2 if unicodedata.east_asian_width(char) in 'WF' else 1
        if width + size > columns:
            result.append(line)
            line, width = '', 0
        line += char
        width += size
    result.append(line)
    return result


def generate(
    project: Path,
    paths: list[str],
    output: Path,
    title: str,
    columns: int = 95,
    line_numbers: bool = True,
) -> dict:
    entries, files = [], []
    for relative in paths:
        path = (project / relative).resolve()
        if not path.is_relative_to(project.resolve()):
            raise ValueError('源码路径超出项目')
        data = path.read_bytes()
        lines = data.decode('utf-8-sig').splitlines()
        nonempty = [(i, line) for i, line in enumerate(lines, 1) if line.strip()]
        files.append({
            'path': relative,
            'physical_lines': len(lines),
            'nonempty_lines': len(nonempty),
            'sha256': hashlib.sha256(data).hexdigest(),
        })
        entries.extend({'file': relative, 'line': i, 'text': line} for i, line in nonempty)

    pages = [entries[i:i + 50] for i in range(0, len(entries), 50)]
    selection = list(range(len(pages))) if len(pages) <= 60 else list(range(30)) + list(range(len(pages) - 30, len(pages)))

    wrap_width = columns - 7 if line_numbers else columns
    # 预先计算每个交存页的显示行数，按页内最大显示行数选择紧凑饱满的固定行距，避免页底大空档或溢出
    page_visuals = [
        sum(len(wrapped(e['text'], wrap_width)) for e in pages[idx])
        for idx in selection
    ]
    # A4 高度 297mm，上下边距 18mm/18mm，可用高度约 261mm (~740pt)，预留页眉页脚余量取 705pt
    printable_pt = 705.0
    max_visual = max(page_visuals) if page_visuals else 50
    # 默认字号 8.5pt，基准行距 13.4pt（50 行约占 670pt 铺满整页），若某页折行较多则按该页自适应压缩行距，确保既不留大白也不溢页
    base_font_pt = 8.5 if max_visual <= 68 else 8.0
    base_spacing_pt = 13.4

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(18), Mm(18)
    sec.left_margin, sec.right_margin = Mm(15), Mm(15)
    sec.header_distance, sec.footer_distance = Mm(9), Mm(9)

    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = 'Courier New', Pt(base_font_pt)
    rFonts = normal.element.get_or_add_rPr().get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), 'Courier New')
    rFonts.set(qn('w:hAnsi'), 'Courier New')
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:cs'), 'Courier New')
    fmt = normal.paragraph_format
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.line_spacing = Pt(base_spacing_pt)
    fmt.widow_control = False

    sec.header.paragraphs[0].text = title + ' 源程序'
    sec.header.paragraphs[0].style = normal
    footer = sec.footer.paragraphs[0]
    footer.alignment = 2
    footer.add_run('第 ')
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    footer._p.append(field)
    footer.add_run(' 页')

    page_map = []
    global_indices = {id(e): i for i, e in enumerate(entries, 1)}
    for deliver_page, (original_index, visual) in enumerate(zip(selection, page_visuals), 1):
        items = pages[original_index]
        # 按当前页显示行数计算精确固定行距（上限 13.6pt，下限 9.2pt），既铺满整页又绝不溢页
        page_spacing = round(min(13.6, max(9.2, printable_pt / max(visual, 1))), 2)
        for j, e in enumerate(items):
            p = doc.add_paragraph()
            if j == 0 and deliver_page > 1:
                p.paragraph_format.page_break_before = True
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            p.paragraph_format.line_spacing = Pt(page_spacing)
            chunks = wrapped(e['text'], wrap_width)
            if line_numbers:
                text = f"{global_indices[id(e)]:05d}  " + ('\n       '.join(chunks))
            else:
                text = '\n'.join(chunks)
            run = p.add_run(text)
            run.font.size = Pt(base_font_pt)
        page_map.append({
            'delivery_page': deliver_page,
            'full_source_page': original_index + 1,
            'source_lines': len(items),
            'display_lines': visual,
            'line_spacing_pt': page_spacing,
            'first': {'file': items[0]['file'], 'line': items[0]['line']},
            'last': {'file': items[-1]['file'], 'line': items[-1]['line']},
        })

    doc.core_properties.title = title + ' 源程序'
    doc.core_properties.author = ''
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    report = {
        'title': title,
        'physical_lines': sum(f['physical_lines'] for f in files),
        'nonempty_lines': len(entries),
        'full_source_pages': len(pages),
        'selected_pages': len(selection),
        'selection': '全部' if len(pages) <= 60 else '前30页和后30页',
        'line_numbers': line_numbers,
        'columns': columns,
        'max_display_lines': max_visual,
        'files': files,
        'page_map': page_map,
    }
    output.with_suffix('.manifest.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--project', type=Path, required=True)
    parser.add_argument('--files', type=Path, required=True, help='按交存顺序列出相对路径的JSON数组')
    parser.add_argument('--output', type=Path, required=True)
    parser.add_argument('--title', required=True)
    parser.add_argument('--columns', type=int, default=95, help='每行显示列宽，全角按2列计')
    parser.add_argument('--no-line-numbers', action='store_true', help='关闭全局非空行号（默认开启）')
    args = parser.parse_args()
    result = generate(
        args.project,
        json.loads(args.files.read_text(encoding='utf-8-sig')),
        args.output,
        args.title,
        columns=args.columns,
        line_numbers=not args.no_line_numbers,
    )
    print(json.dumps({k: v for k, v in result.items() if k not in ('files', 'page_map')}, ensure_ascii=False))
