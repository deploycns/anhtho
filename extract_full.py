import sys
sys.stdout.reconfigure(encoding='utf-8')
from docx import Document

files = [
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 2.docx', 'BAI2'),
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 3.docx', 'BAI3'),
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 4.docx', 'BAI4'),
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 5.docx', 'BAI5'),
    (r'd:\PORTFOLIO_THREAD\anhtho\BÁO CÁO BÀI 6.docx', 'BAI6'),
]

for path, label in files:
    print(f'\n\n========== {label} ==========')
    try:
        doc = Document(path)
        for p in doc.paragraphs:
            if p.text.strip():
                style = p.style.name if p.style else ''
                print(f'[{style}] {p.text}')
    except Exception as e:
        print(f'Error: {e}')
