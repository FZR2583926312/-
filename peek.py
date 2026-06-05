import re
from pathlib import Path

file_path = Path('工程案例/河北省阜平县石漕沟水库枢纽工程地质灾害危险性评估报告_utf8.txt')
text = file_path.read_text(encoding='utf-8', errors='ignore')

idx = text.rfind('以往工作程度')
if idx != -1:
    print("====== 以往工作程度 ======")
    print(text[idx:idx+1500])

idx = text.rfind('评估范围与级别的确定')
if idx != -1:
    print("====== 评估范围与级别的确定 ======")
    print(text[idx-500:idx+500])
