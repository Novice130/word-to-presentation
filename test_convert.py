from docx import Document
from app import parse_docx, create_pptx

# create sample docx
doc = Document()
doc.add_paragraph('Maths Quiz Title')
doc.add_paragraph('')
# question with options and 'a.)' style labels and extra blank lines
doc.add_paragraph('1. What is 2+2?')
doc.add_paragraph('')
doc.add_paragraph('a.) 3')
doc.add_paragraph('')
doc.add_paragraph('b.) 4')
doc.add_paragraph('')
doc.add_paragraph('c.) 5')
doc.add_paragraph('')
doc.add_paragraph('d.) 6')

# long question that would wrap
long_q = 'Solve the following equation: ' + ('x+'*200)
doc.add_paragraph('')
doc.add_paragraph(long_q)

doc.save('sample_test.docx')

# parse and convert
with open('sample_test.docx','rb') as f:
    title, qs = parse_docx(f)
    pptx_io = create_pptx(title, qs)
    with open('sample_output.pptx','wb') as out:
        out.write(pptx_io.read())

print('Wrote sample_output.pptx')
