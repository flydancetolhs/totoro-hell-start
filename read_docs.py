
import pdfplumber
import docx
import warnings
import os
warnings.filterwarnings('ignore')

ROOT = r'D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001'
OUT = ROOT + r'\read_output.txt'

def read_pdf(path, max_pages=None, label=''):
    result = f'\n\n{"="*60}\n{label}\n{"="*60}\n'
    try:
        with pdfplumber.open(path) as pdf:
            pages = pdf.pages if max_pages is None else pdf.pages[:max_pages]
            for i, page in enumerate(pages):
                t = page.extract_text()
                if t and t.strip():
                    result += f'\n--- 第{i+1}頁 ---\n{t}\n'
            result += f'\n（本文件共{len(pdf.pages)}頁）\n'
    except Exception as e:
        result += f'\n[讀取失敗: {e}]\n'
    return result

def read_docx(path, label=''):
    result = f'\n\n{"="*60}\n{label}\n{"="*60}\n'
    try:
        doc = docx.Document(path)
        for p in doc.paragraphs:
            if p.text.strip():
                result += p.text + '\n'
        for i, t in enumerate(doc.tables):
            result += f'\n[表格{i+1}]\n'
            for row in t.rows:
                cells = [c.text.strip() for c in row.cells]
                result += ' | '.join(cells) + '\n'
    except Exception as e:
        result += f'\n[讀取失敗: {e}]\n'
    return result

output = ''

# 1. 提示詞範本
output += read_pdf(
    ROOT + r'\通用型提示詞範本\警察機關現場勘察報告撰寫提示詞（通用型）-黃鉦華.pdf',
    label='【提示詞1】警察機關現場勘察報告撰寫提示詞-黃鉦華'
)
output += read_pdf(
    ROOT + r'\通用型提示詞範本\刑案現場勘察報告撰寫提示詞（通用型）-石紹恩.pdf',
    label='【提示詞2】刑案現場勘察報告撰寫提示詞-石紹恩'
)
output += read_pdf(
    ROOT + r'\通用型提示詞範本\提示詞-通用型-交通事故勘察報告撰寫指南與指令集.pdf',
    label='【提示詞3】交通事故勘察報告提示詞'
)

# 2. 模版DOCX
output += read_docx(
    ROOT + r'\範本\1140708-黃鉦驊涉妨害公務案\1140702\1140708證物處理報告書2-黃鉦驊涉嫌公危及妨害公務案.docx',
    label='【模版】1140708證物處理報告書2-黃鉦驊'
)

# 3. 本案主要 PDF
output += read_pdf(
    ROOT + r'\1150221-葉東澔搶奪-公危案\葉東澔採證初報-續報.pdf',
    label='【本案】葉東澔採證初報-續報'
)
output += read_pdf(
    ROOT + r'\1150221-葉東澔搶奪-公危案\分局卷宗-含重大刑案通報單.pdf',
    label='【本案】分局卷宗-含重大刑案通報單'
)
output += read_pdf(
    ROOT + r'\1150221-葉東澔搶奪-公危案\20260221144857.pdf',
    label='【本案】20260221144857.pdf'
)

# 寫出
with open(OUT, 'w', encoding='utf-8') as f:
    f.write(output)

print(f'完成！已輸出至 {OUT}')
print(f'總字數: {len(output)}')
