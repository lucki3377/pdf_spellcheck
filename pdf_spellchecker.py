"""pdf_spellchecker.py

간단한 PDF 페이지별 맞춤법/문법 검사기 초기 구현
- PyMuPDF(fitz)로 페이지별 텍스트 추출
- langdetect 기반 언어 감지(간단 휴리스틱: 한글 포함 시 'ko')
- language_tool_python으로 맞춤법/문법 검사(한국어/영어)
- 사용자 사전(무시할 단어 리스트) 적용
- 결과를 CSV로 출력

주의: language_tool_python 사용을 위해서는 Java 런타임이 필요합니다.
"""

from typing import List, Dict, Tuple, Optional, Set, Callable
import argparse
import csv
import os
import sys
import re
import subprocess
import shutil
import threading

# Optional: Windows COM support for Office conversions
try:
    import win32com.client
    HAS_WIN32 = True
except Exception:
    HAS_WIN32 = False

try:
    import fitz  # PyMuPDF
except Exception as e:
    print("PyMuPDF (fitz) 를 찾을 수 없습니다. 설치: pip install pymupdf")
    raise

try:
    from langdetect import detect
except Exception:
    print("langdetect 를 찾을 수 없습니다. 설치: pip install langdetect")
    raise

try:
    import language_tool_python
except Exception:
    print("language_tool_python 를 찾을 수 없습니다. 설치: pip install language_tool_python\n또한 LanguageTool은 Java 런타임이 필요합니다.")
    raise

# Optional: py-hanspell을 사용하여 네이버 맞춤법 검사기를 활용할 수 있습니다.
try:
    from hanspell import spell_checker
    HAS_HANSPELL = True
except Exception:
    HAS_HANSPELL = False

import difflib

# Tool availability helper (used by GUI to show status)
_tool_status_cache = None

def get_tool_status():
    """Return a dict with availability of tools: {'en': bool, 'ko': bool, 'hanspell': bool}
    Caches the result to avoid expensive repeated checks.
    """
    global _tool_status_cache
    if _tool_status_cache is not None:
        return _tool_status_cache
    status = { 'en': False, 'ko': False, 'hanspell': bool(HAS_HANSPELL) }
    try:
        # Check en-US availability
        language_tool_python.LanguageTool('en-US')
        status['en'] = True
    except Exception:
        status['en'] = False
    try:
        language_tool_python.LanguageTool('ko')
        status['ko'] = True
    except Exception:
        status['ko'] = False
    _tool_status_cache = status
    return status


def extract_text_by_page(pdf_path: str) -> List[Tuple[int, str]]:
    """PDF를 열어 페이지별 텍스트를 반환합니다. (page_index(1-based), text)"""
    doc = fitz.open(pdf_path)
    pages = []
    for i in range(len(doc)):
        page = doc[i]
        text = page.get_text().strip()
        pages.append((i + 1, text))
    return pages


def detect_language_for_text(text: str) -> str:
    """간단한 언어 감지: 한글 포함 -> 'ko', 아니면 langdetect로 감지"""
    if any("\uac00" <= ch <= "\ud7af" for ch in text):
        return "ko"
    try:
        lang = detect(text)
        return lang
    except Exception:
        return "unknown"


def load_user_dict(path: Optional[str]) -> Dict:
    """사용자 사전 로드
    - 일반 단어는 그대로 저장
    - 정규식 패턴은 라인 앞에 `re:` 접두사를 붙여 지정 (예: re:^\d+$)
    반환값: { 'words': set([...]), 'regex': [compiled_pattern, ...] }
    """
    if not path:
        return {"words": set(), "regex": []}
    if not os.path.exists(path):
        raise FileNotFoundError(f"사용자 사전 파일을 찾을 수 없습니다: {path}")
    words = set()
    patterns = []
    with open(path, encoding="utf-8") as f:
        for line in f:
            w = line.strip()
            if not w:
                continue
            if w.startswith("re:"):
                pat = w[3:].strip()
                try:
                    patterns.append(re.compile(pat))
                except re.error:
                    # 잘못된 정규식은 무시하고 계속
                    continue
            else:
                words.add(w)
    return {"words": words, "regex": patterns}


def create_user_dict_template(path: str) -> bool:
    """Create a template user_dict.txt if it does not exist. Returns True if created."""
    if not path:
        return False
    if os.path.exists(path):
        return False
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        content = (
            "# user_dict.txt - 사용자 사전 템플릿\n"
            "# 한 줄에 하나의 단어 또는 're:' 접두사로 정규식 패턴을 입력하세요.\n"
            "# 예시:\n"
            "# Microsoft\n"
            "# 회사이름\n"
            "# re:^\\d+$   # 숫자만 있는 토큰을 정규식으로 처리\n"
            "# (주석 처리는 # 으로 시작)\n"
        )
        with open(path, 'w', encoding='utf-8') as f:
            f.write(content)
        return True
    except Exception:
        return False


def is_ignored(text_fragment: str, user_dict: Dict) -> bool:
    """사용자 사전(정확단어 또는 정규식)에 매칭되는지 확인"""
    if not text_fragment:
        return False
    if text_fragment in user_dict.get("words", set()):
        return True
    for pat in user_dict.get("regex", []):
        if pat.search(text_fragment):
            return True
    return False


def check_korean_with_hanspell(text: str, user_dict: Dict) -> List[Dict]:
    """py-hanspell 결과 기반으로 원문/수정 텍스트의 차이를 뽑아서 리포트합니다.
    부분적인 오타 위치를 계산하기 위해 difflib를 사용합니다.
    """
    results = []
    if not HAS_HANSPELL:
        return results
    try:
        res = spell_checker.check(text)
        corrected = getattr(res, 'checked', None)
    except Exception:
        return results

    if not corrected or corrected == text:
        return results

    seq = difflib.SequenceMatcher(None, text, corrected)
    for tag, i1, i2, j1, j2 in seq.get_opcodes():
        if tag == 'equal':
            continue
        original = text[i1:i2]
        corrected_part = corrected[j1:j2]
        if is_ignored(original, user_dict):
            continue
        results.append({
            "offset": i1,
            "length": i2 - i1,
            "error_text": original,
            "message": "hanspell 결과 기반 오타",
            "suggestions": corrected_part,
            "source": "hanspell",
        })
    return results


def check_common_rules(text: str, user_dict: Dict) -> List[Dict]:
    """간단 규칙/사전 기반 검사: 자주 발생하는 오타 맵핑과 반복/특수문자/공백 감지"""
    COMMON_KOREAN_MISTAKES = {
        "안녕하세오": "안녕하세요",
        "맞춤법오류": "맞춤법 오류",
        "샘플입니다": "샘플입니다",  # 예시로 동일한 단어도 둘 수 있음
    }
    results = []
    for wrong, correct in COMMON_KOREAN_MISTAKES.items():
        start = 0
        while True:
            idx = text.find(wrong, start)
            if idx == -1:
                break
            if is_ignored(wrong, user_dict):
                start = idx + 1
                continue
            results.append({
                "offset": idx,
                "length": len(wrong),
                "error_text": wrong,
                "message": "간단 규칙/사전 기반 오타",
                "suggestions": correct,
                "source": "간단 규칙/사전 기반",
            })
            start = idx + len(wrong)

    # 반복 문자(예: 'ㅋㅋㅋㅋ' 같은 연속자)나 이중 공백 등 간단 탐지
    for m in re.finditer(r"(.)\1{3,}", text):
        frag = m.group(0)
        ch = frag[0]
        start = m.start()
        end = m.end()
        ignored = False
        ignored_reason = ""
        # 무한 반복 숫자(예: 0000)나 소수부분(예: 99.0000)은 무시
        if ch.isdigit():
            ignored = True
            ignored_reason = "반복 숫자 또는 소수"
        # 점(.) 반복은 숫자의 소수점 일부일 수 있으므로 앞뒤 숫자와 인접하면 무시
        elif ch == '.':
            if (start > 0 and text[start - 1].isdigit()) or (end < len(text) and text[end].isdigit()):
                ignored = True
                ignored_reason = "소수점 일부"
            else:
                # 단순 점 연속은 포맷 용도일 가능성 -> 무시
                ignored = True
                ignored_reason = "포맷 용도"
        # 하이픈 반복은 목차 같은 포맷(예: ------1)일 가능성이 있어 숫자 인접 시 무시
        elif ch == '-':
            rest = text[end:end + 5]
            prev = text[max(0, start - 5):start]
            if re.match(r"^\s*\d", rest) or re.search(r"\d\s*$", prev):
                ignored = True
                ignored_reason = "목차 포맷"
            else:
                # 단순한 하이픈 연속은 포맷 용도 -> 무시
                ignored = True
                ignored_reason = "목차 포맷"
        elif ch == '·':
            rest = text[end:end + 5]
            prev = text[max(0, start - 5):start]
            if re.match(r"^\s*\d", rest) or re.search(r"\d\s*$", prev):
                ignored = True
                ignored_reason = "목차 포맷"
            else:
                ignored = True
                ignored_reason = "목차 포맷"
        if is_ignored(frag, user_dict):
            ignored = True
            ignored_reason = "user_dict"

        results.append({
            "offset": m.start(),
            "length": len(frag),
            "error_text": frag,
            "message": "repeated characters",
            "suggestions": frag[0],
            "source": "반복 문자 규칙",
            "ignored": ignored,
            "ignored_reason": ignored_reason,
        })

    # Multiple spaces: only spaces (not tabs)
    for m in re.finditer(r" {2,}", text):
        frag = m.group(0)
        start = m.start()
        end = m.end()
        # line context
        line_start = text.rfind('\n', 0, start) + 1
        line_end = text.find('\n', end)
        if line_end == -1:
            line_end = len(text)
        line = text[line_start:line_end]
        ignored = False
        ignored_reason = ""
        # adjacent to digits (e.g., right-aligned page numbers) -> ignore
        if (start > 0 and text[start - 1].isdigit()) or (end < len(text) and text[end].isdigit()):
            ignored = True
            ignored_reason = "adjacent_digits"
        # if line contains multiple space-groups, likely table-like formatting -> ignore
        if len(list(re.finditer(r" {2,}", line))) > 1:
            ignored = True
            ignored_reason = ignored_reason or "테이블 포맷"
        if is_ignored(frag, user_dict):
            ignored = True
            ignored_reason = "사용자 사전 적용"
        results.append({
            "offset": start,
            "length": len(frag),
            "error_text": frag,
            "message": "multiple spaces",
            "suggestions": " ",
            "source": "간단 규칙/사전 기반",
            "ignored": ignored,
            "ignored_reason": ignored_reason,
        })

    # Tabs: detect separately and suggest single space
    for m in re.finditer(r"[\t\x00]+", text):
        frag = m.group(0)
        start = m.start()
        end = m.end()
        # line context
        line_start = text.rfind('\n', 0, start) + 1
        line_end = text.find('\n', end)
        if line_end == -1:
            line_end = len(text)
        line = text[line_start:line_end]
        ignored = False
        ignored_reason = ""
        # tabs adjacent to digits or multiple tabs in line -> table-like -> ignore
        if (start > 0 and text[start - 1].isdigit()) or (end < len(text) and text[end].isdigit()) or len(list(re.finditer(r"[\t\x00]+", line))) > 1:
            ignored = True
            ignored_reason = "디자인 용도"
        if is_ignored(frag, user_dict):
            ignored = True
            ignored_reason = "사용자 사전"
        results.append({
            "offset": start,
            "length": len(frag),
            "error_text": frag,
            "message": "tab characters",
            "suggestions": " ",
            "source": "간단 규칙/사전 기반",
            "ignored": ignored,
            "ignored_reason": ignored_reason,
        })

    return results


def check_text_with_tool(text: str, tool: language_tool_python.LanguageTool, user_dict: Dict) -> List[Dict]:
    matches = tool.check(text)
    results = []
    for m in matches:
        # robust attribute access to support different language_tool_python versions
        start = getattr(m, 'offset', None)
        if start is None:
            start = getattr(m, 'start', None)
        length = getattr(m, 'errorLength', None)
        if length is None:
            length = getattr(m, 'error_length', None)
        # 안전하게 슬라이스
        error_text = ""
        try:
            if isinstance(start, int) and isinstance(length, int) and start + length <= len(text):
                error_text = text[start:start + length]
        except Exception:
            error_text = ""
        # 적용된 사용자 사전 필터: 에러로 검출된 텍스트가 사용자 사전에 포함되면 무시
        if error_text and is_ignored(error_text, user_dict):
            continue
        message = getattr(m, 'message', '')
        replacements = getattr(m, 'replacements', None)
        suggestions = ",".join(replacements) if replacements else ""
        results.append({
            "offset": start,
            "length": length,
            "error_text": error_text,
            "message": message,
            "suggestions": suggestions,
            "source": "language_tool",
        })
    return results


def process_pdf_rows(pdf_path: str, user_dict: Dict, tool_en, tool_ko) -> List[Dict]:
    """PDF 검사만 수행하고 rows 리스트를 반환합니다 (CSV 쓰지 않음)."""
    pages = extract_text_by_page(pdf_path)
    rows: List[Dict] = []
    for page_num, text in pages:
        if not text:
            continue
        lang = detect_language_for_text(text)
        # 간단히 ko/en에 매핑
        if lang.startswith('ko'):
            lang_label = 'ko'
            issues = []
            # 우선 공통 규칙 기반 검사 (언어 불문)
            rule_issues = check_common_rules(text, user_dict)
            issues.extend(rule_issues)
            # hanspell이 가능하면 hanspell 결과 추가
            if HAS_HANSPELL:
                hanspell_issues = check_korean_with_hanspell(text, user_dict)
                issues.extend(hanspell_issues)
            # LanguageTool 한국어가 가능하면 추가 검사
            if tool_ko is not None:
                lt_issues = check_text_with_tool(text, tool_ko, user_dict)
                issues.extend(lt_issues)
        elif lang.startswith('en'):
            lang_label = 'en'
            issues = []
            # 공통 규칙 기반 검사
            rule_issues = check_common_rules(text, user_dict)
            issues.extend(rule_issues)
            if tool_en is not None:
                lt_issues = check_text_with_tool(text, tool_en, user_dict)
                issues.extend(lt_issues)
        else:
            # 기본 영어 검사 사용
            tool = tool_en
            lang_label = lang
            issues = []
            # 공통 규칙 기반 검사
            rule_issues = check_common_rules(text, user_dict)
            issues.extend(rule_issues)
            if tool is not None:
                lt_issues = check_text_with_tool(text, tool, user_dict)
                issues.extend(lt_issues)

        for it in issues:
            off = it.get('offset')
            ln = it.get('length') or 0
            ctx = ""
            try:
                if isinstance(off, int):
                    s = max(0, off - 30)
                    e = off + ln + 30
                    ctx = text[s:e]
            except Exception:
                ctx = ""
            rows.append({
                "page": page_num,
                "language": lang_label,
                "source": it.get('source', ''),
                "error_text": it.get('error_text'),
                "context": ctx,
                "offset": off,
                "length": ln,
                "message": it.get('message'),
                "suggestions": it.get('suggestions'),
                "ignored": bool(it.get('ignored', False)),
                "ignored_reason": it.get('ignored_reason', ''),
            })
    return rows


def convert_office_to_pdf(input_path: str, out_dir: Optional[str] = None, logger: Optional[Callable[[str], None]] = None) -> Optional[str]:
    """Convert .ppt/.pptx/.doc/.docx to PDF.
    Returns path to converted PDF or None on failure.
    Uses Microsoft Office via COM on Windows if available, otherwise tries LibreOffice (`soffice`)."""
    base, ext = os.path.splitext(input_path)
    ext = ext.lower()
    if not out_dir:
        out_dir = os.path.dirname(input_path) or os.getcwd()
    out_pdf = os.path.join(out_dir, os.path.basename(base) + '.pdf')

    # Try Windows COM (MS Office) first
    if HAS_WIN32:
        try:
            if ext in ('.ppt', '.pptx'):
                if logger: logger(f"Converting PowerPoint to PDF via COM: {input_path}")
                ppt = win32com.client.Dispatch('PowerPoint.Application')
                ppt.Visible = 1
                pres = ppt.Presentations.Open(input_path, WithWindow=False)
                pres.SaveAs(out_pdf, 32)  # 32 = ppSaveAsPDF
                pres.Close()
                ppt.Quit()
                return out_pdf
            elif ext in ('.doc', '.docx'):
                if logger: logger(f"Converting Word to PDF via COM: {input_path}")
                word = win32com.client.Dispatch('Word.Application')
                doc = word.Documents.Open(input_path)
                doc.SaveAs(out_pdf, FileFormat=17)  # 17 = wdFormatPDF
                doc.Close()
                word.Quit()
                return out_pdf
        except Exception as e:
            if logger: logger(f"COM conversion failed: {e}")
            # fallthrough to LibreOffice

    # Try LibreOffice headless
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if soffice:
        try:
            if logger: logger(f"Converting via LibreOffice: {input_path}")
            res = subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', out_dir, input_path], capture_output=True, text=True)
            if res.returncode == 0:
                if os.path.exists(out_pdf):
                    return out_pdf
            else:
                if logger: logger(f"LibreOffice conversion failed: {res.stderr}")
        except Exception as e:
            if logger: logger(f"LibreOffice conversion error: {e}")
    else:
        if logger: logger("LibreOffice (soffice) not found in PATH.")

    return None


def process_paths(paths: List[str], user_dict_path: Optional[str], out_csv: str, logger: Optional[Callable[[str], None]] = None):
    """Process a list of files (PDF only). Aggregates and writes a single CSV to `out_csv`.
    logger is an optional callable that receives progress messages.
    """
    user_dict = load_user_dict(user_dict_path)

    # Init LanguageTool once
    tool_en = None
    tool_ko = None
    try:
        tool_en = language_tool_python.LanguageTool('en-US')
    except Exception as e:
        if logger: logger(f"LanguageTool en-US 초기화 실패: {e}")
    try:
        tool_ko = language_tool_python.LanguageTool('ko')
    except Exception as e:
        # If LanguageTool does not support 'ko' in this environment, it raises ValueError
        # with message like "unsupported language: 'ko'". This is expected in some setups
        # and can be safely ignored (we fallback to hanspell/rules). Only log unexpected errors.
        msg = str(e).lower()
        if not (isinstance(e, ValueError) and 'unsupported language' in msg):
            if logger: logger(f"LanguageTool ko 초기화 실패: {e}")
        # leave tool_ko as None to indicate not available


    all_rows: List[Dict] = []
    for p in paths:
        if logger: logger(f"Processing: {p}")
        ext = os.path.splitext(p)[1].lower()
        # Only accept PDFs now
        if ext != '.pdf':
            if logger: logger(f"Skipping non-PDF file (only PDF supported): {p}")
            continue
        pdf_path = p

        try:
            rows = process_pdf_rows(pdf_path, user_dict, tool_en, tool_ko)
            # Add filename/page prefix to page number for uniqueness
            for r in rows:
                r['file'] = os.path.basename(p)
            all_rows.extend(rows)
        except Exception as e:
            if logger: logger(f"Error processing {pdf_path}: {e}")

    # CSV 출력: include file column
    fieldnames = ["파일명", "페이지 번호", "언어", "검사도구", "오타 텍스트", "내용", "오타 길이", "위반 규칙", "수정 제안", "오타 예외", "예외 사유"]
    with open(out_csv, "w", newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in all_rows:
            writer.writerow({
                "파일명": r.get('file'),
                "페이지 번호": r.get('page'),
                "언어": r.get('language'),
                "검사도구": r.get('source'),
                "오타 텍스트": r.get('error_text'),
                "내용": r.get('context', ''),
                "오타 길이": r.get('length'),
                "위반 규칙": r.get('message'),
                "수정 제안": r.get('suggestions'),
                "오타 예외": r.get('ignored', False),
                "예외 사유": r.get('ignored_reason', ''),
            })

    if logger: logger(f"완료: {len(all_rows)}개의 이슈를 {out_csv}에 저장했습니다.")

    # 간단한 요약 출력
    pages_with_issues = sorted({r['page'] for r in all_rows}) if all_rows else []
    if pages_with_issues:
        print("오류 있는 페이지:", pages_with_issues)
    else:
        print("오류 없음: 모든 페이지가 깨끗합니다.")


def main():
    parser = argparse.ArgumentParser(description="PDF 맞춤법/문법 검사기 (PDF 전용, 페이지별, 한국어/영어 지원)")
    parser.add_argument("--input", "-i", required=True, help="입력 파일 경로 (PDF)")
    parser.add_argument("--out", "-o", default="out.csv", help="출력 CSV 경로")
    parser.add_argument("--user-dict", "-u", help="사용자 사전(무시할 단어 목록) 파일 경로 (UTF-8, 한 줄에 하나의 단어)")

    args = parser.parse_args()
    # Use process_paths for CLI too, logging to stdout via print
    process_paths([args.input], args.user_dict, args.out, logger=print)


if __name__ == '__main__':
    main()
