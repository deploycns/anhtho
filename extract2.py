import sys
sys.stdout.reconfigure(encoding='utf-8')
from docx import Document

files = [
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 2.docx', 'BAI2'),
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 3.docx', 'BAI3'),
]

for path, label in files:
    print(f'\n\n========== {label} ==========')
    doc = Document(path)
    for p in doc.paragraphs:
        if p.text.strip():
            print(f'[{p.style.name}] {p.text}')
