import re
from pathlib import Path

file_path = Path('工程案例/河北省阜平县石漕沟水库枢纽工程地质灾害危险性评估报告_utf8.txt')
text = file_path.read_text(encoding='utf-8', errors='ignore')

# 找到正文的前言位置
start_idx = text.find('前言')
if start_idx != -1:
    text = text[start_idx+2:]
start_idx = text.find('前言')
if start_idx != -1:
    text = text[start_idx:]

# 我们列出所有的章和节标题
headings = []
for m in re.finditer(r'^[ \t]*(第[一二三四五六七八九十]+章[ \t]+.*|[一二三四五六七八九十]+、.*)$', text, re.MULTILINE):
    headings.append((m.start(), m.group(1).strip()))

for i in range(len(headings)):
    start_idx = headings[i][0]
    title = headings[i][1]
    
    # 找到本标题行的结束
    end_of_title = text.find('\n', start_idx)
    if end_of_title == -1: end_of_title = start_idx + len(title)
    
    end_idx = headings[i+1][0] if i+1 < len(headings) else len(text)
    
    content = text[end_of_title:end_idx]
    clean_content = re.sub(r'\s+', '', content)
    print(f"{title}: {len(clean_content)}字")
