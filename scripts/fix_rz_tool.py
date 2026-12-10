"""仅修正本地副本的不足60页重复补页逻辑，不运行外部仓库代码。"""
import argparse
from pathlib import Path

parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--repo', type=Path, required=True, help='待修正的 rz_code 工具本地副本目录')
args = parser.parse_args()
target = args.repo.resolve() / 'src/doc_generator.py'
source = target.read_text(encoding='utf-8')
start = source.index('            elif total_pages < 60:')
end = source.index('            else:', start)
source = source[:start] + '''            elif total_pages < 60:
                # 不足60页全部交存，禁止重复代码补足页数。
                for file_info in formatted_files:
                    self._add_file_code(doc, file_info)

''' + source[end:]
source = source.replace('总页数需要至少60页，如果超过60页则取前30页和后30页', '不足60页全部整理，超过60页取前30页和后30页')
compile(source, str(target), 'exec')
target.write_text(source, encoding='utf-8')
print('不足60页重复补页分支已移除，语法检查通过')
