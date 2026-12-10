"""按固定50条非空源代码行分页，不足60页全部、超过60页取前后30页。"""
import argparse
import hashlib
import json
import unicodedata
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


def wrapped(text: str, columns: int = 95) -> list[str]:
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
    line_numbers: bool = False,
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

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(16), Mm(15)
    sec.left_margin, sec.right_margin = Mm(15), Mm(15)
    sec.header_distance, sec.footer_distance = Mm(8), Mm(8)

    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = 'Courier New', Pt(7.5)
    rFonts = normal.element.get_or_add_rPr().get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), 'Courier New')
    rFonts.set(qn('w:hAnsi'), 'Courier New')
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:cs'), 'Courier New')
    fmt = normal.paragraph_format
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = Pt(9.0)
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
    wrap_width = columns - 7 if line_numbers else columns
    for deliver_page, original_index in enumerate(selection, 1):
        items = pages[original_index]
        visual = sum(len(wrapped(e['text'], wrap_width)) for e in items)
        for j, e in enumerate(items):
            p = doc.add_paragraph()
            if j == 0 and deliver_page > 1:
                p.paragraph_format.page_break_before = True
            chunks = wrapped(e['text'], wrap_width)
            if line_numbers:
                text = f"{global_indices[id(e)]:05d}  " + ('\n       '.join(chunks))
            else:
                text = '\n'.join(chunks)
            run = p.add_run(text)
            run.font.size = Pt(7.5)
        page_map.append({
            'delivery_page': deliver_page,
            'full_source_page': original_index + 1,
            'source_lines': len(items),
            'display_lines': visual,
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
    parser.add_argument('--line-numbers', action='store_true', help='是否输出全局非空行号（默认不输出）')
    args = parser.parse_args()
    result = generate(
        args.project,
        json.loads(args.files.read_text(encoding='utf-8-sig')),
        args.output,
        args.title,
        columns=args.columns,
        line_numbers=args.line_numbers,
    )
    print(json.dumps({k: v for k, v in result.items() if k not in ('files', 'page_map')}, ensure_ascii=False))
