import zipfile
with zipfile.ZipFile('SOC_Assistant_Major_Project_Report_FINAL.docx', 'r') as z:
    xml = z.read('word/document.xml').decode('utf-8')

pics = xml.count('<a:blip ')
tables = xml.count('<w:tbl>')
paras = xml.count('<w:p ')
pbreaks = xml.count('w:type="page"')
print(f'Inline images: {pics}')
print(f'Tables: {tables}')
print(f'XML page-break elements: {pbreaks}')
print(f'Paragraph elements: {paras}')
# estimate
text_pages = 12285 / 350
fig_pages = pics * 0.7   # each figure ~0.7 pages (5.8in wide = 3.5in tall roughly)
tbl_pages = tables * 0.4
chapter_pages = 8  # 8 manual page breaks before each chapter
print(f'Text pages: {text_pages:.1f}')
print(f'Figure pages: {fig_pages:.1f}')
print(f'Table pages: {tbl_pages:.1f}')
print(f'Chapter header pages: {chapter_pages}')
print(f'TOTAL ESTIMATED: {text_pages+fig_pages+tbl_pages+chapter_pages:.0f}')
