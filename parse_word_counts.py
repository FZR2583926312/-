import re
from pathlib import Path

file_path = Path('工程案例/河北省阜平县石漕沟水库枢纽工程地质灾害危险性评估报告_utf8.txt')
text = file_path.read_text(encoding='utf-8', errors='ignore')

# 找到正文的前言位置
start_idx = text.rfind('前言')
if start_idx != -1:
    text = text[start_idx:]

sections = [
    '一、任务由来', '二、评估目的', '三、评估依据', 
    '第一章', '一、工程概况', '二、以往工作程度', '三、工作方法', '四、评估范围', '五、评估的地质灾害类型', 
    '第二章', '一、区域地质背景', '二、气象', '三、地形地貌', '四、地层岩性', '五、地质构造', '六、工程地质条件', '七、水文地质条件', '八、人类工程活动', 
    '第三章', '一、地质灾害类型特征', '二、地质灾害危险性现状', '三、现状评估结论', 
    '第四章', '一、工程建设引发', '二、建设工程遭受', '三、预测评估结论', 
    '第五章', '一、地质灾害危险性综合评估原则', '二、地质灾害危险性综合分区评估', '三、建设场地适宜性', '四、防治措施', 
    '第六章', '一、结论', '二、建议'
]

indices = []
for s in sections:
    # 找每一节的开始位置（用正则表达式，确保它是行首或者只是前面有空格）
    pattern = r'^[ \t]*' + re.escape(s) + r'.*$'
    match = re.search(pattern, text, re.MULTILINE)
    if match:
        indices.append((match.start(), s))

indices.sort(key=lambda x: x[0])

counts = {}
for i in range(len(indices)):
    title = indices[i][1]
    
    # 获取标题的完整行
    end_of_title_match = re.search(r'^.*$', text[indices[i][0]:], re.MULTILINE)
    title_full_len = end_of_title_match.end() if end_of_title_match else len(title)
    
    start_val = indices[i][0] + title_full_len
    end_val = indices[i+1][0] if i + 1 < len(indices) else len(text)
    content = text[start_val:end_val]
    clean_content = re.sub(r'\s+', '', content)
    counts[title] = len(clean_content)

print('--- 各模块字数统计 ---')
for k, v in counts.items():
    print(f'{k}: {v}字')
