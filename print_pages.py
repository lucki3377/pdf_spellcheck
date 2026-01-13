import fitz

doc = fitz.open('sample_test.pdf')
for i in range(len(doc)):
    text = doc[i].get_text()
    print(f'--- Page {i+1} ---')
    print(repr(text))
