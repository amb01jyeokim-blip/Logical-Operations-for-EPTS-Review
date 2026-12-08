# -*- coding: utf-8 -*-
"""
EPTS 추진내역 검색도구 — 엑셀 불리언 검색 FILTER 함수식 생성기 (Streamlit 웹앱)

실행 방법
    pip install -r requirements.txt     (streamlit 버전을 고정해 설치)
    streamlit run excel_boolean_filter_sq.py
    배포할 때는 .streamlit/config.toml 을 함께 둔다 (오류 상세 숨김, XSRF 보호, 사용 통계 끔).

검색어 규칙 (한 칸 안에서)
    *   : AND  (예: 블록체인*보안)
    +   : OR   (예: AI+인공지능)
    ~   : NOT  (예: ~빅데이터)
    ( ) : 묶음 (예: (AI+인공지능)*~빅데이터)
    연산순서 ~ > * > + , 조건 간 AND 연결
    검색어 속 ? 는 글자 그대로 찾는다 (엑셀 SEARCH 와일드카드로 쓰이지 않게 ~? 로 바꿔 넣음).

발간일 조건
    [컬럼명 | 발간일자(시작·종료) | 범위] 순으로 입력한다. 시작일만, 종료일만 골라도 되고 둘 다 비우면 빠진다.
    범위의 값이 날짜(일련번호)이든 '2026-06-09', '2026.06.09', '2026. 6. 9.', '20260609' 같은 글자이든
    같은 날짜로 읽어 비교한다. 빈 칸·오류 값·날짜로 읽을 수 없는 값은 결과에서 빠지며 FILTER 전체를
    오류로 만들지 않는다. 종료일은 그날 하루 전체(시각이 붙은 값 포함)를 포함한다.

출력되는 함수식
    =VSTACK(머리글 행, FILTER(전체 영역, 조건, 결과 없음 행))
    머리글 행은 전체 영역 범위 바로 위 행이다 (예: data!A2:AL20196 → data!$A$1:$AL$1).
    Microsoft 365 또는 Excel 2024 (LET·VSTACK·EXPAND 지원)에서 동작한다.

경로 입력
    엑셀 범위 (예: A2:A100, data!A2:A100). 함수식에는 절대참조로 들어간다 (예: data!$A$2:$A$100).
    쉼표로 여러 범위를 적으면 이어 붙여서 검색 (예: A2:A100, C2:C100).
    모든 검색·날짜 범위는 전체 영역 범위와 같은 행이어야 한다 (다르면 FILTER가 #VALUE! 를 내므로 미리 막는다).

결과를 직접 고치려면
    화면 하단의 매크로(SpillToValues)로 동적 배열 결과를 값으로 바꾼다.
"""
import base64
import re
from datetime import date
from functools import lru_cache

import streamlit as st

OPERATORS = "+*~()"
EMPTY_MSG = "검색 결과가 없습니다."   # 결과 없음 문구 (화면에서 바꾸지 않음)
MULTILINE = "줄바꿈"
ONELINE = "한 줄"

# KDI 시그니처 색상 (오렌지 · 차콜 · 라이트그레이)
ORANGE, CHARCOAL, LIGHT_GRAY = "#F37321", "#3C3C3B", "#D9D9D9"

# 셀(A2) / 열(A) / 행(2) 주소. 이미 $가 붙어 있어도 인식한다.
ADDRESS = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)|\$?([A-Za-z]{1,3})|\$?(\d+)")

# [보안] 범위 입력 허용 목록.
#   시트명: 'Sheet 1' 처럼 작은따옴표로 감싼 이름, 또는 문자·숫자·_·. 로만 된 이름.
#           외부 통합문서([Book.xlsx]), 경로(\ /), 함수식 문자는 허용하지 않는다.
#   이름 정의 / 간단한 표 참조(Table1[열이름])는 그대로 허용한다. 표 열이름에 제어문자(줄바꿈·탭)는 받지 않는다.
SHEET = re.compile(r"'(?:[^'\[\]\\/?*:]|'')+'|[^\W][\w.]*")
BARE_SHEET = re.compile(r"[^\W\d][\w.]*")
NAME = re.compile(r"(?:[^\W\d]|\\)[\w.]*(?:\[[^\[\]'\"(),;:!&=<>+\-*/^@#$%{}\t\n\r\f\v]+\])?")

MAX_QUERY_LEN = 500       # 검색어 최대 길이
MAX_PATH_LEN = 200        # 범위 입력 최대 길이
MAX_DEPTH = 30            # 괄호·~ 최대 중첩 깊이
MAX_TERM_LEN = 255        # 엑셀 함수식 안 문자열 상수 한도
MAX_FORMULA_LEN = 8192    # 엑셀 함수식 길이 한도
MAX_DATE_SERIAL = 2958465  # 9999-12-31. 이보다 큰 수는 20260609 같은 yyyymmdd 로 읽는다.


# ─────────────────────────── 검색어 해석 ───────────────────────────
class QueryError(ValueError):
    """검색어 문법 오류."""


class RangeError(ValueError):
    """범위 입력 오류."""


def search_text(term: str) -> str:
    """SEARCH 와일드카드 ? 를 글자 그대로 찾도록 ~? 로 바꾼다. (* 와 ~ 는 연산자라 검색어에 남지 않는다.)"""
    return term.replace("?", "~?")


def tokenize(text: str) -> list[str]:
    """검색어를 연산자와 단어로 나눈다."""
    tokens, word = [], ""
    for ch in text:
        if ch in OPERATORS:
            if word.strip():
                tokens.append(word.strip())
            tokens.append(ch)
            word = ""
        else:
            word += ch
    if word.strip():
        tokens.append(word.strip())
    return tokens


def join(kind: str, items: list) -> tuple:
    """같은 연산이 겹치면 한 단계로 펼친다. 예: (A+B)+C → A+B+C"""
    if len(items) == 1:
        return items[0]
    flat = []
    for item in items:
        flat += item[1] if item[0] == kind else [item]
    return (kind, flat)


def parse(text: str) -> tuple:
    """검색어를 트리로 변환한다. 노드: ("term", 단어) / ("not", 노드) / ("and"|"or", [노드...])"""
    if len(text) > MAX_QUERY_LEN:
        raise QueryError(f"검색어는 {MAX_QUERY_LEN}자 이하로 입력하세요.")
    tokens = tokenize(text)
    pos = 0
    level = 0

    def nested(fn):
        """[보안] 괄호·~ 중첩 깊이를 제한해 RecursionError를 막는다."""
        nonlocal level
        level += 1
        if level > MAX_DEPTH:
            raise QueryError(f"괄호·~ 중첩은 {MAX_DEPTH}단계까지 가능합니다.")
        try:
            return fn()
        finally:
            level -= 1

    def peek():
        return tokens[pos] if pos < len(tokens) else None

    def take() -> str:
        nonlocal pos
        pos += 1
        return tokens[pos - 1]

    def chain(operator: str, kind: str, operand) -> tuple:
        items = [operand()]
        while peek() == operator:
            take()
            items.append(operand())
        return join(kind, items)

    def expr() -> tuple:
        return chain("+", "or", term)

    def term() -> tuple:
        return chain("*", "and", factor)

    def factor() -> tuple:
        token = peek()
        if token is None:
            raise QueryError("연산자 뒤에 검색어가 없습니다.")
        if token in ")+*":
            raise QueryError(f"'{token}' 앞에 검색어가 없습니다.")
        take()
        if token == "~":
            return ("not", nested(factor))
        if token == "(":
            node = nested(expr)
            if peek() != ")":
                raise QueryError("닫는 괄호 ')'가 없습니다.")
            take()
            return node
        if len(search_text(token)) > MAX_TERM_LEN:
            raise QueryError(f"검색어 하나는 {MAX_TERM_LEN}자 이하여야 합니다 (엑셀 한도).")
        return ("term", token)

    node = expr()
    if peek() == ")":
        raise QueryError("여는 괄호 '('가 없습니다.")
    if peek() is not None:
        raise QueryError(f"'{peek()}' 앞에 연산자(*, +)가 없습니다.")
    return node


# ─────────────────────────── 범위 검증 ───────────────────────────
def split_csv(text: str) -> list[str]:
    """쉼표로 구분된 문자열을 리스트로 변환한다."""
    return [t.strip() for t in (text or "").replace("，", ",").split(",") if t.strip()]


def quote(text: str) -> str:
    """엑셀 문자열 리터럴로 변환한다 (큰따옴표 이스케이프)."""
    return '"' + text.replace('"', '""') + '"'


def split_ref(ref: str) -> tuple[str, str | None, list | None]:
    """[보안] 범위 입력을 허용 목록으로 검증하고 (시트 접두어, 이름, 주소 조각)으로 나눈다.
    셀 범위면 이름이 None, 이름 정의·표 참조면 주소 조각이 None 이다.
    그 밖의 입력(함수식, 외부 통합문서, DDE 등)은 RangeError 를 낸다."""
    ref = ref.strip()
    if len(ref) > MAX_PATH_LEN:
        raise RangeError(f"범위는 {MAX_PATH_LEN}자 이하로 입력하세요.")
    sheet, bang, address = ref.rpartition("!")
    prefix = ""
    if bang:
        if not SHEET.fullmatch(sheet):
            raise RangeError(f"'{ref}'의 시트 이름을 쓸 수 없습니다.")
        # 숫자로 시작하거나 셀 주소처럼 보이는 시트명은 엑셀이 따옴표를 요구한다.
        if not sheet.startswith("'") and (not BARE_SHEET.fullmatch(sheet) or ADDRESS.fullmatch(sheet)):
            sheet = f"'{sheet}'"
        prefix = sheet + "!"
    parts = [ADDRESS.fullmatch(p.strip()) for p in address.split(":")]
    kinds = {"cell" if m.group(1) else "col" if m.group(3) else "row" for m in parts if m}
    if len(parts) > 2 or not all(parts) or len(kinds) > 1 or (len(parts) == 1 and kinds != {"cell"}):
        if NAME.fullmatch(address.strip()):
            return prefix, address.strip(), None
        raise RangeError(f"'{ref}'는 올바른 범위가 아닙니다.")
    return prefix, None, parts


def absolute(ref: str) -> str:
    """범위를 절대참조로 바꾼다. 예: data!F2:F100 → data!$F$2:$F$100, A:A → $A:$A
    이름 정의·간단한 표 참조는 그대로 둔다."""
    prefix, name, parts = split_ref(ref)
    if name:
        return prefix + name

    def fix(m: re.Match) -> str:
        if m.group(1):
            return f"${m.group(1).upper()}${m.group(2)}"
        if m.group(3):
            return f"${m.group(3).upper()}"
        return f"${m.group(4)}"

    return prefix + ":".join(fix(m) for m in parts)


def row_span(ref: str):
    """범위가 차지하는 행. 셀 범위면 (첫 행, 끝 행), 열 전체면 "col", 알 수 없으면(이름 등) None."""
    _, name, parts = split_ref(ref)
    if name:
        return None
    if parts[0].group(1):
        rows = [int(m.group(2)) for m in parts]
        return (min(rows), max(rows))
    return "col" if parts[0].group(3) else None


def header_ref(ret_path: str) -> str | None:
    """전체 영역 범위 바로 위 행(머리글)을 절대참조로 만든다. 예: data!A2:AL100 → data!$A$1:$AL$1"""
    prefix, name, parts = split_ref(ret_path)
    if name or not parts[0].group(1):
        return None
    top = min(int(m.group(2)) for m in parts)
    if top <= 1:
        return None
    return prefix + ":".join(f"${m.group(1).upper()}${top - 1}" for m in parts)


def range_expr(path: str) -> str:
    """경로 입력을 절대참조 범위식으로 변환한다. 여러 범위는 공백을 두고 이어 붙인다."""
    return '&" "&'.join(absolute(p) for p in split_csv(path))


def span_text(span) -> str:
    return "열 전체" if span == "col" else f"{span[0]}~{span[1]}행"


def check_rows(ref: str, ret_span, where: str, errors: list[str]) -> None:
    """검색·날짜 범위가 전체 영역과 같은 행인지 확인한다. 다르면 FILTER가 #VALUE! 를 내거나 행이 어긋난다."""
    try:
        span = row_span(ref)
    except RangeError:
        return
    if span is not None and ret_span is not None and span != ret_span:
        errors.append(f"{where}: 행({span_text(span)})이 전체 영역 범위({span_text(ret_span)})와 다릅니다.")


# ─────────────────────────── 함수식 생성 로직 ───────────────────────────
def date_expr(day: date) -> str:
    """날짜를 엑셀 DATE 함수로 변환한다. 예: 2026-06-09 → DATE(2026,6,9)"""
    return f"DATE({day.year},{day.month},{day.day})"


def date_value_expr(rng: str, multiline: bool) -> str:
    """날짜 범위를 날짜 일련번호 배열로 읽는 식. 날짜·날짜 문자열·yyyymmdd 를 모두 받는다.
    읽을 수 없는 값은 오류가 되고, 비교식의 IFERROR 에서 0(제외)으로 바뀐다."""
    if not multiline:
        return (f'LET(raw,{rng},'
                'txt,SUBSTITUTE(SUBSTITUTE(TRIM(raw),". ","."),".","-"),'
                'cut,IF(RIGHT(txt)="-",LEFT(txt,LEN(txt)-1),txt),'
                'num,IF(ISNUMBER(raw),raw,--cut),'
                f'IF(num>{MAX_DATE_SERIAL},DATE(INT(num/10000),MOD(INT(num/100),100),MOD(num,100)),num))')
    return (f'LET(raw, {rng},\n'
            '  txt, SUBSTITUTE(SUBSTITUTE(TRIM(raw), ". ", "."), ".", "-"),\n'
            '  cut, IF(RIGHT(txt) = "-", LEFT(txt, LEN(txt) - 1), txt),\n'
            '  num, IF(ISNUMBER(raw), raw, --cut),\n'
            f'  IF(num > {MAX_DATE_SERIAL}, DATE(INT(num / 10000), MOD(INT(num / 100), 100), MOD(num, 100)), num))')


def node_cond(node: tuple, rng: str, gap: str = "") -> str:
    """트리를 엑셀 조건식으로 변환한다. gap은 쉼표·연산자 사이에 넣는 공백이다."""
    kind, body = node
    if kind == "term":
        return f"ISNUMBER(SEARCH({quote(search_text(body))},{gap}{rng}))"
    if kind == "not":
        return f"NOT({node_cond(body, rng, gap)})"
    parts = [node_cond(n, rng, gap) for n in body]
    if kind == "and":
        return "(" + f"{gap}*{gap}".join(parts) + ")"
    return "((" + f"{gap}+{gap}".join(parts) + f"){gap}>{gap}0)"


def field_conds(node: tuple, rng: str, multiline: bool) -> list[str]:
    """한 검색칸의 조건식 목록을 만든다.
    줄바꿈 표시에서는 바깥 AND를 조건별로 나누고, 바깥 OR은 검색어마다 줄을 바꾼다."""
    if not multiline:
        return [node_cond(node, rng)]
    conds = []
    for n in (node[1] if node[0] == "and" else [node]):
        if n[0] == "or":
            parts = [node_cond(x, rng, " ") for x in n[1]]
            conds.append("((" + " +\n  ".join(parts) + ") > 0)")
        else:
            conds.append(node_cond(n, rng, " "))
    return conds


def date_parts(v: dict, ret_span) -> tuple[list[tuple[str, str]], list[str], list[str]]:
    """날짜 조건을 (LET 변수 목록, 조건식 목록, 오류목록)으로 변환한다.
    예: dt_1 := 발간일 범위를 날짜로 읽은 배열, 조건 IFERROR((dt_1>=DATE(2026,6,9))*(dt_1<DATE(2026,12,31)+1),0)"""
    lets, conds, errors = [], [], []
    gap = " " if v["multiline"] else ""
    for i, d in enumerate(v["dates"]):
        if not (d["start"] or d["end"]):
            continue
        ranges = split_csv(d["path"])
        if not ranges:
            errors.append(f"{d['label']}의 범위가 비어 있습니다.")
            continue
        if len(ranges) > 1:
            errors.append(f"{d['label']}의 범위는 하나만 입력하세요.")
            continue
        if d["start"] and d["end"] and d["start"] > d["end"]:
            errors.append(f"{d['label']}의 시작일이 종료일보다 늦습니다.")
            continue
        try:
            rng = absolute(ranges[0])
        except RangeError as e:
            errors.append(f"{d['label']}: {e}")
            continue
        check_rows(ranges[0], ret_span, f"{d['label']} 범위", errors)
        name = f"dt_{i + 1}"
        lets.append((name, date_value_expr(rng, v["multiline"])))
        tests = []
        if d["start"]:
            tests.append(f"({name}{gap}>={gap}{date_expr(d['start'])})")
        if d["end"]:
            tests.append(f"({name}{gap}<{gap}{date_expr(d['end'])}{gap}+{gap}1)")
        conds.append(f"IFERROR({f'{gap}*{gap}'.join(tests)},{gap}0)")
    return lets, conds, errors


def assemble(ret: str, header: str | None, lets: list[tuple[str, str]], conds: list[str],
             multiline: bool) -> str:
    """=LET(날짜 변수, VSTACK(머리글, FILTER(전체 영역, 조건, 결과 없음 행))) 을 만든다.
    결과 없음 문구는 EXPAND로 머리글과 같은 열 수로 늘려 VSTACK이 #N/A 로 채우지 않게 한다."""
    if not multiline:
        empty = f'EXPAND({quote(EMPTY_MSG)},1,COLUMNS({ret}),"")'
        body = f"FILTER({ret}," + "*".join(conds) + f",{empty})"
        if header:
            body = f"VSTACK({header},{body})"
        if lets:
            body = "LET(" + "".join(f"{n},{e}," for n, e in lets) + body + ")"
        return "=" + body

    base = "  " if lets else ""

    def filter_block(indent: str) -> str:
        pad = indent + "  "
        lines = [c.replace("\n", "\n" + pad) for c in conds]
        empty = f'EXPAND({quote(EMPTY_MSG)}, 1, COLUMNS({ret}), "")'
        return f"FILTER({ret},\n{pad}" + f" *\n{pad}".join(lines) + f",\n{pad}{empty})"

    if header:
        body = f"VSTACK({header},\n{base}  " + filter_block(base + "  ") + ")"
    else:
        body = filter_block(base)
    if not lets:
        return "=" + body
    head = "=LET(\n" + "".join(f"  {n}, " + e.replace("\n", "\n    ") + ",\n" for n, e in lets)
    return head + "  " + body + "\n)"


def node_text(node: tuple, top: bool = True) -> str:
    """트리를 AND / OR / NOT 표기로 변환한다."""
    kind, body = node
    if kind == "term":
        return body
    if kind == "not":
        return "NOT " + node_text(body, top=False)
    text = f" {kind.upper()} ".join(node_text(n, top=False) for n in body)
    return text if top else f"({text})"


def check_common(v: dict, active: list[dict]) -> list[str]:
    """[보안] 함수식에 들어갈 모든 범위 입력을 함수식 생성 전에 검증한다."""
    errors = []
    ret_span = None
    if not v["ret_path"].strip():
        errors.append("전체 영역 범위가 비어 있습니다.")
    else:
        try:
            absolute(v["ret_path"])
            ret_span = row_span(v["ret_path"])
        except RangeError as e:
            errors.append(f"전체 영역 범위: {e}")
    for f in active:
        paths = split_csv(f["path"])
        if not paths:
            errors.append(f"{f['label']}의 검색 대상 범위가 비어 있습니다.")
        for p in paths:
            try:
                absolute(p)
            except RangeError as e:
                errors.append(f"{f['label']} 범위: {e}")
                continue
            check_rows(p, ret_span, f"{f['label']} 범위", errors)
    return errors


def build_preview(v: dict) -> tuple[str, list[str]]:
    """입력된 검색어와 날짜 조건을 (Query Preview, 오류목록)으로 변환한다."""
    lines, errors = [], []
    for f in v["fields"]:
        if not f["query"].strip():
            continue
        try:
            lines.append(f"({f['label']}: {node_text(parse(f['query']))})")
        except QueryError as e:
            errors.append(f"{f['label']}: {e}")
    for d in v["dates"]:
        if d["start"]:
            lines.append(f"({d['label']} >= {d['start'].isoformat()})")
        if d["end"]:
            lines.append(f"({d['label']} <= {d['end'].isoformat()})")
    return "\nAND ".join(lines), errors


def build_formula(v: dict) -> tuple[str, list[str], list[str]]:
    """입력한 검색어와 날짜를 넣은 함수식을 (함수식, 안내, 오류목록)으로 만든다."""
    active = [f for f in v["fields"] if f["query"].strip()]
    errors = check_common(v, active)
    if errors:
        return "", [], errors
    ret_span = row_span(v["ret_path"])
    conds = []
    for f in active:
        try:
            conds += field_conds(parse(f["query"]), range_expr(f["path"]), v["multiline"])
        except QueryError as e:
            errors.append(f"{f['label']}: {e}")
    lets, dconds, derrors = date_parts(v, ret_span)
    conds += dconds
    errors += derrors
    if not active and not dconds and not derrors:
        errors.append("검색어 또는 발간일 조건을 하나 이상 입력하세요.")
    if errors:
        return "", [], errors
    header = header_ref(v["ret_path"])
    notes = [] if header else [
        "전체 영역 범위 위에 머리글 행을 찾을 수 없어(1행부터 시작하거나 이름·열 전체 참조) VSTACK 머리글 없이 출력합니다."]
    return assemble(absolute(v["ret_path"]), header, lets, conds, v["multiline"]), notes, []


# ─────────────────────────── 값으로 바꾸기 매크로 ───────────────────────────
# [보안] 사용자 입력이 전혀 들어가지 않는 고정 코드다.
VBA_CODE = """Option Explicit

' 동적 배열(스필) 결과를 값으로 바꿔 직접 수정할 수 있게 한다.
' 결과 영역 안의 아무 셀이나 선택하고 실행한다. (Ctrl+A → 복사 → 값 붙여넣기와 같은 동작)
Public Sub SpillToValues()
    Dim target As Range
    Dim values As Variant

    On Error Resume Next
    If ActiveCell.HasSpill Then Set target = ActiveCell.SpillParent.SpillingToRange
    On Error GoTo 0

    If target Is Nothing Then
        MsgBox "동적 배열 결과 안의 셀을 선택한 뒤 실행하세요.", vbExclamation
        Exit Sub
    End If
    If MsgBox(target.Address(False, False) & " 영역의 함수식을 값으로 바꿉니다." & vbCrLf & _
              "이 작업은 Ctrl+Z로 되돌릴 수 없습니다. 계속할까요?", vbOKCancel + vbQuestion) <> vbOK Then Exit Sub

    values = target.Value
    target.Value = values
    target.Select
End Sub
"""


def vba_module_bytes() -> bytes:
    """VBA 편집기 '파일 가져오기'용 .bas. VBA는 시스템 코드페이지(한국어 Windows: CP949)로 읽는다."""
    text = 'Attribute VB_Name = "SpillToValues"\n' + VBA_CODE
    return text.replace("\n", "\r\n").encode("cp949")


MACRO_GUIDE = """
1. 매크로 사용 통합문서(.xlsm)에서 **Alt+F11** → **파일 › 파일 가져오기**로 `SpillToValues.bas`를 넣거나,
   **삽입 › 모듈**에 위 코드를 붙여넣습니다.
2. (선택) **Alt+F8** › `SpillToValues` › **옵션**에서 단축키를 **Ctrl+Shift+V**로 지정합니다.
3. 결과 영역 안의 셀을 선택하고 실행하면 함수식이 값으로 바뀌어 셀을 직접 고칠 수 있습니다.

매크로 없이 하려면: 함수식 셀 선택 → **Ctrl+A** → **Ctrl+C** → **Ctrl+Alt+V** → **V** → **Enter**.
결과 옆에 붙어 있는 다른 데이터까지 함께 선택될 수 있으니 매크로 사용을 권장합니다.
"""


# ─────────────────────────────── 화면 ───────────────────────────────
DEFAULT_FIELDS = [
    # (항목명, 검색어, 검색 대상 범위)
    ("발간처", "기획예산처+금융위원회", "data!F2:F20196"),
    ("초록", "(AI*인공지능)+중소기업*~교육", "data!I2:I20196"),
]

DEFAULT_DATES = [
    # (항목명, 시작일, 종료일, 날짜 범위)
    ("발간일", date(2026, 6, 9), None, "data!K2:K20196"),
]

RULES = """
| 기호 | 의미 | 예 |
|:---:|:---:|:---|
| `*` | AND | `블록체인*보안` |
| `+` | OR | `AI+인공지능` |
| `~` | NOT | `~빅데이터` |
| `( )` | 묶음 | `(AI+인공지능)*~빅데이터` |

우선순위는 `~` > `*` > `+` 이고, 칸과 칸은 AND로 연결됩니다.
"""

REFERENCES = """
**PRISMA (체계적 문헌고찰 보고 지침)**
- Page MJ, McKenzie JE, Bossuyt PM, et al. The PRISMA 2020 statement: an updated guideline for reporting
  systematic reviews. *BMJ*. 2021;372:n71. [doi:10.1136/bmj.n71](https://doi.org/10.1136/bmj.n71)
- Rethlefsen ML, Kirtley S, Waffenschmidt S, et al. PRISMA-S: an extension to the PRISMA Statement for
  Reporting Literature Searches in Systematic Reviews. *Systematic Reviews*. 2021;10:39.
  [doi:10.1186/s13643-020-01542-z](https://doi.org/10.1186/s13643-020-01542-z)

**증거기반 (Evidence-based)**
- Sackett DL, Rosenberg WMC, Gray JAM, Haynes RB, Richardson WS. Evidence based medicine: what it is and
  what it isn't. *BMJ*. 1996;312:71–72. [doi:10.1136/bmj.312.7023.71](https://doi.org/10.1136/bmj.312.7023.71)
- Commission on Evidence-Based Policymaking. *The Promise of Evidence-Based Policymaking*. Washington, DC; 2017.

**도서관 DB · 검색 전략**
- Lefebvre C, et al. Chapter 4: Searching for and selecting studies. In: *Cochrane Handbook for Systematic
  Reviews of Interventions*. [training.cochrane.org/handbook](https://training.cochrane.org/handbook)
- [국회전자도서관](https://dl.nanet.go.kr) · [RISS](https://www.riss.kr) · [KCI](https://www.kci.go.kr) ·
  [국가정책연구포털 NKIS](https://www.nkis.re.kr)
"""

# 돋보기 아이콘: 라이트그레이 렌즈, 차콜 테, 오렌지 손잡이
ICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">'
    f'<line x1="150" y1="150" x2="226" y2="226" stroke="{ORANGE}" stroke-width="44" stroke-linecap="round"/>'
    f'<circle cx="104" cy="104" r="76" fill="{LIGHT_GRAY}" stroke="{CHARCOAL}" stroke-width="24"/>'
    '<path d="M66 92 A42 42 0 0 1 104 62" fill="none" stroke="#FFFFFF" stroke-width="12" stroke-linecap="round"/>'
    '</svg>'
)

# [보안] unsafe_allow_html 은 아래 고정 문자열에만 쓴다. 사용자 입력은 절대 넣지 않는다.
WATERMARK_HTML = f"""
<style>
.kdi-watermark {{
    position: fixed; right: 18px; bottom: 12px; z-index: 999;
    color: {ORANGE}; font-size: 0.8rem; font-weight: 700; letter-spacing: 0.02em;
    opacity: 0.9; pointer-events: none; user-select: none;
}}
</style>
<div class="kdi-watermark">KDI EIEC Internship 2026, AMB</div>
"""


@lru_cache(maxsize=1)
def page_icon():
    """브라우저 탭용 돋보기 아이콘 (ICON_SVG 와 같은 모양을 Pillow로 그린다)."""
    from PIL import Image, ImageDraw

    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.line([(150, 150), (226, 226)], fill=ORANGE, width=44)
    draw.ellipse([204, 204, 248, 248], fill=ORANGE)
    draw.ellipse([28 - 12, 28 - 12, 180 + 12, 180 + 12], fill=CHARCOAL)
    draw.ellipse([28 + 12, 28 + 12, 180 - 12, 180 - 12], fill=LIGHT_GRAY)
    return img.resize((64, 64), Image.LANCZOS)


def title_html() -> str:
    icon = base64.b64encode(ICON_SVG.encode()).decode()
    return (f'<h1 style="display:flex;align-items:center;gap:0.4em;">'
            f'<img src="data:image/svg+xml;base64,{icon}" alt="" style="height:1.1em;"/>'
            f'EPTS 추진내역 검색도구</h1>')


def field(i: int) -> None:
    """[컬럼명 | 검색어 | 범위] 한 줄을 그린다."""
    if i < len(DEFAULT_FIELDS):
        label, query, path = DEFAULT_FIELDS[i]
    else:
        label, query, path = f"검색칸{i + 1}", "", ""
    c1, c2, c3 = st.columns([1, 3, 1.5])
    c1.text_input("컬럼명", value=label, key=f"label{i}", max_chars=50)
    c2.text_input("검색어", value=query, key=f"query{i}", max_chars=MAX_QUERY_LEN,
                  placeholder="예: (AI+인공지능)*~빅데이터")
    c3.text_input("범위", value=path, key=f"path{i}", max_chars=MAX_PATH_LEN, placeholder="예: data!F2:F20196")


def date_field(i: int) -> None:
    """[컬럼명 | 발간일자(시작·종료) | 범위] 한 줄을 그린다."""
    label, start, end, path = DEFAULT_DATES[i]
    limits = dict(min_value=date(1900, 1, 1), max_value=date(2100, 12, 31), format="YYYY-MM-DD")
    c1, c2, c3, c4 = st.columns([1, 1.5, 1.5, 1.5])
    c1.text_input("컬럼명", value=label, key=f"dlabel{i}", max_chars=50)
    c2.date_input("발간일자 (시작)", value=start, key=f"dstart{i}", **limits)
    c3.date_input("발간일자 (종료)", value=end, key=f"dend{i}", **limits)
    c4.text_input("범위", value=path, key=f"dpath{i}", max_chars=MAX_PATH_LEN, placeholder="예: data!K2:K20196")


def sidebar() -> None:
    with st.sidebar:
        st.subheader("설정")
        st.text_input("전체 영역 범위", value="data!A2:AL20196", key="ret_path", max_chars=MAX_PATH_LEN)
        st.selectbox("함수식 표시", [MULTILINE, ONELINE], key="layout")
        st.divider()
        st.subheader("검색어 규칙")
        with st.expander("내부연산자 안내"):
            st.markdown(RULES)
        st.subheader("참고문헌")
        with st.expander("PRISMA · 증거기반 · 도서관 DB"):
            st.markdown(REFERENCES)


MD_SPECIAL = re.compile(r"([\\`*_{}\[\]()#+\-.!|<>~$:=])")


def plain(text: str) -> str:
    """[보안] st.error 등은 마크다운을 해석하므로, 사용자 입력이 섞인 문구는 이스케이프한다."""
    return MD_SPECIAL.sub(r"\\\1", text)


def show(formula: str, notes: list[str], errors: list[str]) -> None:
    for e in errors:
        st.error(plain(e))
    if not formula:
        return
    st.code(formula, language="excel")
    for n in notes:
        st.caption(n)
    if len(formula) > MAX_FORMULA_LEN:
        st.warning(f"함수식 길이({len(formula):,}자)가 엑셀 한도({MAX_FORMULA_LEN:,}자)를 넘습니다.")


def main() -> None:
    st.set_page_config(page_title="EPTS 추진내역 검색도구", page_icon=page_icon(), layout="wide")
    st.markdown(WATERMARK_HTML, unsafe_allow_html=True)
    sidebar()

    st.markdown(title_html(), unsafe_allow_html=True)
    st.caption("불리언 연산자를 활용해 정부 보도자료를 선별하는 MS Excel 검색 함수식 생성도구입니다.")

    st.subheader("검색조건")
    count = st.number_input("검색조건 개수", min_value=1, max_value=10, value=2, key="count")
    for i in range(count):
        field(i)

    st.subheader("발간일 조건")
    for i in range(len(DEFAULT_DATES)):
        date_field(i)

    values = {"ret_path": st.session_state["ret_path"],
              "multiline": st.session_state["layout"] == MULTILINE}
    values["fields"] = [
        {k: st.session_state[f"{k}{i}"] for k in ("label", "query", "path")}
        for i in range(count)
    ]
    for i, f in enumerate(values["fields"]):
        f["label"] = f["label"].strip() or f"검색칸{i + 1}"
    values["dates"] = [
        {k: st.session_state[f"d{k}{i}"] for k in ("label", "path", "start", "end")}
        for i in range(len(DEFAULT_DATES))
    ]
    for i, d in enumerate(values["dates"]):
        d["label"] = d["label"].strip() or f"날짜{i + 1}"

    preview, preview_errors = build_preview(values)
    st.subheader("연산식 Query Preview")
    st.code(preview or " ", language=None)
    for e in preview_errors:
        st.error(plain(e))

    st.subheader("함수식 Search Filter")
    st.info("첫 줄에 머리글 행이 붙고, 그 아래로 검색 결과가 펼쳐집니다. "
            "Microsoft 365 또는 Excel 2024 (LET·VSTACK·EXPAND 지원)에서 동작합니다.")
    formula, notes, errors = build_formula(values)
    # 검색어 문법 오류는 Query Preview 아래에 이미 표시했으므로 다시 띄우지 않는다.
    show(formula, notes, [e for e in errors if e not in preview_errors])

    st.subheader("결과를 값으로 바꾸기 (직접 수정용)")
    with st.expander("매크로 SpillToValues — 동적 배열 결과를 값으로 바꿔 수정 가능하게 만들기"):
        st.code(VBA_CODE, language="vbnet")
        st.download_button("SpillToValues.bas 내려받기", data=vba_module_bytes(),
                           file_name="SpillToValues.bas", mime="text/plain")
        st.markdown(MACRO_GUIDE)


if __name__ == "__main__":
    main()

#2026.11월 KDI 인턴십
