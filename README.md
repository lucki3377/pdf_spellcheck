# PDF Spellchecker (초기 프로토타입)

기능 요약:

- PDF에서 페이지별 텍스트를 추출합니다. (PyMuPDF)
- 각 페이지의 언어를 감지하고(Language detection), 한국어/영어에 대해 LanguageTool로 검사합니다.
- 사용자 사전 파일을 지원하여 특정 단어는 검사에서 제외할 수 있습니다.
- 결과를 CSV로 저장합니다.

설치:

1. Python 3.8+ 권장
2. 의존성 설치: pip install -r requirements.txt
   - optional: `pip install py-hanspell` (한국어 네이버 맞춤법 검사기)
     - 만약 `pip install py-hanspell`이 실패하면 다음을 시도하세요:
       - python -m pip install --upgrade pip setuptools wheel
       - pip install git+<https://github.com/ssut/py-hanspell.git>
3. LanguageTool(언어 서버)은 Java 런타임이 필요합니다 (OpenJDK 또는 Oracle JRE). 한국어가 설치된 LanguageTool을 사용하려면 한국어 모델이 포함된 LanguageTool 돔을 설치하거나 `LanguageTool` 초기화 시 사용 가능한 언어를 확인하세요.

사용법 예시:
python pdf_spellchecker.py -i sample.pdf -o results.csv -u example_user_dict.txt

주의 및 향후 개선:

- 한국어 전용 검사로 `py-hanspell`(네이버 기반)을 통합했습니다(선택적). 설치: `pip install py-hanspell` 또는 `pip install git+https://github.com/ssut/py-hanspell.git`.
- py-hanspell 설치가 불가능할 경우를 대비해 간단한 규칙/사전 기반 검사(fallback)가 구현되어 있습니다.
- 공백 처리: 이제 `multiple spaces`는 **스페이스(ASCII space)만** 대상으로 하며, **탭(`\t`)은 별도 항목**(`tab characters`)으로 감지됩니다. 각 항목은 `ignored`와 `ignored_reason`으로 이유를 기록합니다(예: `adjacent_digits`, `table_like`, `digit_repeat`, `toc_hyphen`).
- OCR이 필요한 스캔된 PDF는 현재 지원하지 않습니다(추후 pytesseract + pdf2image로 추가 가능).
- Office 변환: Windows 환경에서 Microsoft Office가 설치되어 있으면 PowerPoint/Word 자동 변환(COM)을 통해 `pptx`/`docx`를 PDF로 변환할 수 있습니다. LibreOffice(`soffice`)가 PATH에 있다면 대체로 변환이 가능합니다.
- GUI: `pdf_spellchecker_gui.py`로 간단한 GUI 실행이 가능합니다(파일 선택, 사용자 사전, 출력 경로, Office 변환 옵션). Windows에서 Python이 없는 PC에서도 실행하려면 PyInstaller로 빌드하여 단일 exe를 생성하세요. 예시: `pyinstaller --onefile --windowed pdf_spellchecker_gui.py`.
- CSV 출력에는 추가로 `file`, `source`(검사 도구: `rule`|`hanspell`|`language_tool`), `context`(오류 주변 텍스트), `ignored`, `ignored_reason` 열이 포함됩니다.
- 긴 페이지나 복잡한 레이아웃의 경우 오탐이 있을 수 있습니다. 사용자 사전과 후처리 규칙으로 보완하세요.
