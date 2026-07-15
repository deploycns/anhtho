import mammoth
import os

files = [
    "BÁO CÁO BÀI 2.docx",
    "BÁO CÁO BÀI 3.docx",
    "BÁO CÁO BÀI 4.docx",
    "BÁO CÁO BÀI 5.docx",
    "BÁO CÁO BÀI 6.docx"
]

for f in files:
    print(f"Converting {f}...")
    with open(f, "rb") as docx_file:
        result = mammoth.convert_to_html(docx_file)
        html = result.value
        messages = result.messages
        # print(messages)
        
        html_file = f.replace('.docx', '.html')
        with open(html_file, "w", encoding='utf-8') as hf:
            hf.write(html)
print("Done")
