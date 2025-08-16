import os, json, glob
import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import requests

# ---------------- 配置 ----------------
with open('config.json', 'r', encoding='utf-8') as f:
    CFG = json.load(f)

API_KEY   = CFG['api_key']
URL       = "https://dashscope.aliyuncs.com/api/v1/services/aigc/text-generation/generation"
HEADERS   = {"Authorization": f"Bearer {API_KEY}", "Content-Type": "application/json"}

os.makedirs('output', exist_ok=True)

# ---------------- 工具函数 ----------------
def extract_qa(excel_path):
    df = pd.read_excel(excel_path, header=None)
    qa = []
    for _, *row in df.itertuples(index=False):
        cells = [str(x) for x in row if pd.notna(x)]
        if len(cells) >= 2:
            qa.append((cells[-2], cells[-1]))
    return qa

def gen_conclusion(qa_list):
    text = '\n'.join([f"{q}：{a}" for q, a in qa_list])
    prompt = f"你是银行合规专家，基于以下信息生成简洁专业的尽职调查结论（含风险点与建议）：\n{text}"
    payload = {
        "model": "qwen-turbo",
        "input": {"messages": [{"role": "user", "content": prompt}]}
    }
    try:
        resp = requests.post(URL, json=payload, headers=HEADERS, timeout=20)
        return resp.json()['output']['choices'][0]['message']['content']
    except Exception as e:
        return f"（结论生成失败：{e}）"

def set_font(run, font_name, size):
    run.font.name = font_name
    run.font.size = Pt(size)

def build_word(person_name, qa):
    tpl = Document('template.docx')
    for p in tpl.paragraphs:
        if 'XX支行XX行长' in p.text:
            p.text = p.text.replace('XX支行XX行长', f'{person_name}行长')
            p.runs[0].bold = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_font(p.runs[0], '黑体', 22)

    idx = 0
    for para in tpl.paragraphs:
        if para.text.strip() in ('回复：', '结论：'):
            if idx < len(qa):
                para.text = qa[idx][1]
                for run in para.runs:
                    set_font(run, '仿宋', 16)
                idx += 1
            elif para.text.strip() == '结论：':
                para.text = gen_conclusion(qa)
                for run in para.runs:
                    set_font(run, '仿宋', 16)

    for p in tpl.paragraphs:
        p.paragraph_format.line_spacing = CFG['line_spacing']
    return tpl

# ---------------- 主循环 ----------------
files = glob.glob('尽职调查报告汇总-*.xlsx')
for file in files:
    name = file.replace('尽职调查报告汇总-', '').replace('.xlsx', '')
    qa   = extract_qa(file)
    doc  = build_word(name, qa)
    out  = f'output/{name}尽职调查报告.docx'
    doc.save(out)
    print(f'已生成：{out}')

print('全部完成！')