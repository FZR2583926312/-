import re
from pathlib import Path

file_path = Path('工程案例/河北省阜平县石漕沟水库枢纽工程地质灾害危险性评估报告_utf8.txt')
text = file_path.read_text(encoding='utf-8', errors='ignore')

# 跳过前言之前的目录部分
start_idx = text.find('前言')
if start_idx != -1:
    text = text[start_idx+2:]
start_idx = text.find('前言')
if start_idx != -1:
    text = text[start_idx:]

headings = re.findall(r'^[ \t]*(?:第[一二三四五六七八九十]+章|[一二三四五六七八九十]+、).*$', text, re.MULTILINE)
for h in headings:
    print(repr(h.strip()))
