from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os

c = canvas.Canvas("sample_test.pdf", pagesize=A4)
width, height = A4

# Try to register a Korean font from Windows fonts (Malgun Gothic)
font_name = "Helvetica"
malgun_path = r"C:\Windows\Fonts\malgun.ttf"
if os.path.exists(malgun_path):
    try:
        pdfmetrics.registerFont(TTFont('Malgun', malgun_path))
        font_name = 'Malgun'
    except Exception as e:
        print(f"Warning: Malgun font 등록 실패: {e}")

# Page 1: Korean with typos
text = "안녕하세요. 이 문서는 샘플입니다. 몇몇 오타가 포함되어 있습니다. 예: 잘못된 단어 -> 안녕하세오, 맞춤법오류"
c.setFont(font_name, 12)
c.drawString(40, height - 40, text)

# Page 2: English with typos
c.showPage()
text2 = "Ths is a sample page with a few erors. Please chek spelling and grammer."
c.setFont("Helvetica", 12)
c.drawString(40, height - 40, text2)

# Page 3: Corner cases for repeated characters
c.showPage()
text3 = "Number test: 99.0000\nTOC-like: ------1\nTab test:\t\tHere\nA   B    C\nLaugh test: ㅋㅋㅋㅋ\nDots: ......\n"
c.setFont(font_name, 12)
# drawString does not support newlines; use drawText for multi-line strings
textobj = c.beginText(40, height - 40)
textobj.setFont(font_name, 12)
for line in text3.split('\n'):
    textobj.textLine(line)
c.drawText(textobj)

c.save()
print('Generated sample_test.pdf (font: %s)' % font_name)
