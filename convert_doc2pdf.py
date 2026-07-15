from docx2pdf import convert
import os

files = [f for f in os.listdir('.') if f.endswith('.docx')]
for f in files:
    print(f"Converting {f}...")
    convert(f)
print("Done")
