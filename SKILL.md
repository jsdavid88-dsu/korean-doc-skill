---
name: korean-doc
description: Korean document full toolkit - read (kordoc), write/template (pyhwpx), convert between HWP/HWPX/PDF/XLSX/DOCX. Use when user works with Korean documents.
---

# korean-doc — 한국 문서 통합 스킬

읽기(kordoc) + 쓰기/양식 복제(pyhwpx)를 결합한 한국 문서 자동화 스킬.

## When to Use

- HWP, HWPX, PDF, XLSX, DOCX 파일을 파싱/변환할 때
- 기존 양식을 열어서 내용만 바꿀 때 (양식 복제)
- 새 HWP 문서를 코드로 생성할 때
- 문서 비교(diff), 양식 필드 추출할 때
- "이 PDF 읽어서 공문 양식에 넣어줘" 같은 복합 워크플로우

## 환경 분기

| 환경 | 읽기 | 쓰기 |
|------|------|------|
| **Windows + 한글 설치** | kordoc (MCP/CLI) | **pyhwpx** (COM) ★ 권장 |
| **서버/Mac/Linux** | kordoc (MCP/CLI) | kordoc `markdownToHwpx()` (제한적) |

> pyhwpx는 한글 프로그램이 직접 렌더링하므로 **파일 손상 없음**. XML 직접 조작(hwpxskill)은 손상 빈번하므로 비권장.

---

# Part 1: 읽기 — kordoc

## MCP 도구 (권장)

- `kordoc_parse` — 문서 → Markdown
- `kordoc_detect` — 포맷 자동 감지
- `kordoc_metadata` — 메타데이터 추출
- `kordoc_parse_pages` — 특정 페이지만 파싱
- `kordoc_tables` — 테이블만 추출
- `kordoc_compare` — 두 문서 비교
- `kordoc_form_fields` — 양식 필드 추출

## CLI

```bash
npx kordoc ./문서.hwpx                    # 파싱
npx kordoc ./문서.hwpx -o output.md       # 파일 저장
npx kordoc ./문서폴더/ -o ./결과/          # 배치 변환
npx kordoc ./문서.hwpx --json             # JSON 출력
npx kordoc ./문서.pdf --pages 1-5         # 페이지 지정
npx kordoc diff ./v1.hwpx ./v2.hwpx       # 문서 비교
npx kordoc watch ./incoming/ -o ./parsed/ # 폴더 감시
```

## TypeScript API

```typescript
import { parse, compare, extractFormFields, markdownToHwpx, detectFormat } from 'kordoc';

const result = await parse('./공문.hwpx');
const diff = await compare('./old.hwpx', './new.hwpx');
const fields = await extractFormFields('./form.hwpx');
await markdownToHwpx(mdString, './output.hwpx');
```

---

# Part 2: 쓰기 — pyhwpx (Windows + 한글 전용)

## 전제 조건

- Windows, 한컴오피스 한글 설치 필수
- `pip install pyhwpx`
- HWP가 COM 서버로 동작

## 2-A. 양식 복제 (기존 문서 열어서 내용 교체) ★ 핵심

### 기본 워크플로우

```python
from pyhwpx import Hwp

hwp = Hwp(visible=False)
hwp.open(r"C:\양식\공문_템플릿.hwp")                  # 기존 양식 열기
# hwp.open(r"C:\양식\템플릿.hwp", arg="template")     # 템플릿 모드 (원본 잠금 안함)

# 필드 목록 확인
fields = hwp.get_field_list()   # "company\x02date\x02item..."
print(hwp.get_field_info())     # [{'name': ..., 'direction': ..., 'memo': ...}]

# 필드에 값 채우기 (서식 그대로 보존!)
hwp.put_field_text({
    "company": "주식회사 ABC",
    "date": "2026-04-07",
    "item": ["항목1", "항목2"],      # 같은 이름 필드 여러 개에 순서대로
    "total": "150,000",
})

hwp.save_as(r"C:\output\결과.hwp")
hwp.save_as(r"C:\output\결과.pdf", format="PDF")   # PDF 변환도 가능
hwp.quit()
```

### put_field_text — 6가지 입력 타입

```python
# 1. 문자열
hwp.put_field_text("company", "ABC Corp")

# 2. 리스트 (같은 이름 필드 여러 개에 순서대로)
hwp.put_field_text("item", ["사과", "바나나", "포도"])

# 3. 딕셔너리 (필드명 → 값)
hwp.put_field_text({"name": "홍길동", "phone": "010-1234-5678"})

# 4. DataFrame (컬럼명 = 필드명)
hwp.put_field_text(df)

# 5. Excel/CSV 파일 경로 (헤더 = 필드명)
hwp.put_field_text("C:/data/data.xlsx")

# 6. Series
hwp.put_field_text(pd.Series({"name": "홍길동", "score": 95}))
```

### {{placeholder}} → 누름틀 자동 변환

일반 문서에 `{{필드명}}`으로 텍스트를 적어두면 한 번에 필드로 변환:

```python
hwp.open(r"C:\양식\raw_template.hwp")
hwp.set_field_by_bracket()   # {{name}} → 누름틀 필드, [[cell]] → 셀 필드
hwp.save_as(r"C:\양식\field_template.hwp")
```

### 찾아바꾸기 (서식 보존)

```python
hwp.find_replace_all("old text", "new text")                    # 전체 바꾸기
hwp.find_replace_all(r"(\d+)년", r"\1 year", regex=True)       # 정규식
hwp.find("검색어", regex=True, TextColor=hwp.rgb_color(255,0,0))  # 조건 검색
```

### 문서 탐색

```python
hwp.move_to_field("field_name")           # 필드로 이동
hwp.move_to_field("field_name", select=True)  # 필드 선택
hwp.get_into_nth_table(0)                 # 첫 번째 표 진입
hwp.MoveDocBegin() / hwp.MoveDocEnd()     # 문서 처음/끝
pos = hwp.get_pos(); hwp.set_pos(*pos)    # 위치 저장/복원
```

## 2-B. 새 문서 생성

### 기본

```python
import time
from pyhwpx import Hwp

hwp = Hwp(new=True, visible=True)
time.sleep(2)   # COM 초기화 대기 (2초 권장)

hwp.insert_text("안녕하세요")
hwp.BreakPara()   # 줄바꿈

hwp.save_as(r"C:\output\new.hwp")
```

### ⚠️ 핵심 함정: 글자 크기는 Height!

```python
# ❌ Size는 내부 단위 → 글자가 개미만해짐
hwp.set_font(FaceName="함초롬바탕", Size=10)

# ✅ Height가 pt 단위
hwp.set_font(FaceName="함초롬바탕", Height=10.0)
hwp.set_font(FaceName="함초롬돋움", Height=12.0, Bold=True)
```

### set_font 파라미터

```python
hwp.set_font(
    FaceName="함초롬바탕",   # 글꼴명
    Height=10.0,             # pt 단위 (float)
    Bold=True,
    Italic=False,
    Underline=False,
    Color=0x000000,          # 0xBBGGRR 순서 주의
)
```

### 문단 설정

```python
hwp.set_para(
    AlignType="Justify",    # "Left", "Center", "Right", "Justify"
    LineSpacing=160,         # 줄간격 (160 = 1.6배)
    LeftMargin=5.0,          # mm
    Indentation=-3.0,        # 음수 = 내어쓰기
)
# ⚠️ 서식 전환 시 반드시 Indentation=0.0, LeftMargin=0.0 리셋!
```

### 페이지 설정

```python
pset = hwp.get_pagedef()
pgdef = pset.PageDef          # ⚠️ pset 아니고 pset.PageDef!
pgdef.LeftMargin = hwp.mili_to_hwp_unit(30)
pgdef.RightMargin = hwp.mili_to_hwp_unit(30)
pgdef.TopMargin = hwp.mili_to_hwp_unit(10)
pgdef.BottomMargin = hwp.mili_to_hwp_unit(10)
hwp.set_pagedef(pset, apply="all")
# ⚠️ 변수명 pd 쓰면 pandas 충돌. pgdef 사용할 것
```

### 표 삽입 — DataFrame

```python
hwp.table_from_data(df, index=False, header=True, header_bold=True)
hwp.MovePos(3)       # ⚠️ 표 탈출 필수!
hwp.BreakPara()
```

### 표 삽입 — COM API (이미지 넣을 때)

```python
pset = hwp.HParameterSet.HTableCreation
hwp.HAction.GetDefault("TableCreate", pset.HSet)   # ⚠️ .HSet 필수!
pset.Rows = 2; pset.Cols = 3
pset.WidthType = 0   # ⚠️ 0만 써라 (자동 전체폭). 2=고정은 불안정
hwp.HAction.Execute("TableCreate", pset.HSet)

# 셀 이동
hwp.HAction.Run("TableRightCell")
hwp.HAction.Run("TableLeftCell")
hwp.HAction.Run("TableLowerCell")
hwp.HAction.Run("TableUpperCell")

# 표 탈출
hwp.MovePos(3); hwp.BreakPara()
```

### 이미지 삽입

```python
# ⚠️ sizeoption=1의 width/height는 mm 단위! (HWPUNIT 아님!)
hwp.insert_picture(filepath, treat_as_char=True, embedded=True,
                   sizeoption=1, width=48, height=27)    # mm

# 표 안에 이미지: sizeoption=3 필수 (셀 맞춤 + 비율 유지)
hwp.insert_picture(filepath, treat_as_char=True, embedded=True, sizeoption=3)
```

### 저장/내보내기

```python
hwp.save()
hwp.save_as(r"C:\output\result.hwp")
hwp.save_as(r"C:\output\result.pdf", format="PDF")
hwp.save_as(r"C:\output\result.docx", format="OOXML")
```

## 2-C. 실전 헬퍼 함수

```python
def section_title(text):
    hwp.set_font(FaceName="함초롬돋움", Height=14.0, Bold=True)
    hwp.set_para(AlignType="Left", LineSpacing=180, LeftMargin=0.0, Indentation=0.0)
    hwp.insert_text(text); hwp.BreakPara()

def body(text):
    hwp.set_font(FaceName="함초롬바탕", Height=11.0, Bold=False)
    hwp.set_para(AlignType="Justify", LineSpacing=180, Indentation=10.0, LeftMargin=0.0)
    hwp.insert_text(text); hwp.BreakPara()

def body_bullet(text):
    hwp.set_font(FaceName="함초롬바탕", Height=11.0, Bold=False)
    hwp.set_para(AlignType="Justify", LineSpacing=180, LeftMargin=5.0, Indentation=-3.0)
    hwp.insert_text("  - " + text); hwp.BreakPara()

def caption(text):
    hwp.set_font(FaceName="함초롬바탕", Height=10.0, Bold=False)
    hwp.set_para(AlignType="Center", LineSpacing=160, Indentation=0.0, LeftMargin=0.0)
    hwp.insert_text(text); hwp.BreakPara()

def insert_table(df):
    hwp.set_font(FaceName="함초롬바탕", Height=10.0, Bold=False)
    hwp.set_para(AlignType="Center", LineSpacing=150, Indentation=0.0, LeftMargin=0.0)
    hwp.table_from_data(df, index=False, header=True, header_bold=True)
    hwp.MovePos(3); hwp.BreakPara()

def blank():
    hwp.set_font(FaceName="함초롬바탕", Height=6.0, Bold=False)
    hwp.set_para(LineSpacing=100, Indentation=0.0, LeftMargin=0.0)
    hwp.insert_text(""); hwp.BreakPara()
```

---

# Part 3: 워크플로우

## PDF → 공문 양식 채우기

```bash
# 1. kordoc으로 PDF 파싱
npx kordoc ./보고서.pdf -o parsed.md
```

```python
# 2. pyhwpx로 공문 양식에 채우기
hwp = Hwp(visible=False)
hwp.open(r"C:\양식\공문.hwp", arg="template")
hwp.put_field_text({"title": "보고서 제목", "body": parsed_content})
hwp.save_as(r"C:\output\공문_완성.hwp")
```

## HWP 문서 비교 후 변경 보고서

```bash
npx kordoc diff ./v1.hwp ./v2.hwp -o changes.md
```

## 대량 문서 생성 (메일머지)

```python
hwp = Hwp(visible=False)
df = pd.read_excel("recipients.xlsx")  # name, address, amount 컬럼

for i, row in df.iterrows():
    hwp.open(r"C:\양식\통지서.hwp", arg="template")
    hwp.put_field_text(row.to_dict())
    hwp.save_as(f"C:/output/통지서_{row['name']}.hwp")
```

---

# 주요 함정 총정리

| 함정 | 증상 | 해결 |
|------|------|------|
| `Size` 사용 | 글자가 극도로 작음 | `Height` 사용 (float, pt) |
| `pset.LeftMargin` | AttributeError | `pset.PageDef.LeftMargin` |
| `pd = pset.PageDef` | pandas 충돌 | `pgdef` 사용 |
| `GetDefault(name, pset)` | COM error | `GetDefault(name, pset.HSet)` |
| WidthType=2 | 표가 작게 나옴 | **WidthType=0** (자동) |
| sizeoption=1 in 표 | 이미지가 셀 뚫음 | **sizeoption=3** |
| `***` 텍스트 | 글머리 기호로 변환 | 텍스트로 대체 |
| 표 삽입 후 텍스트 | 표 안에 갇힘 | `MovePos(3)` + `BreakPara()` |
| time.sleep(1) | COM 초기화 실패 | `time.sleep(2)` |
| `\n` 리터럴 | 문서에 글자로 출력 | `.replace('\\n', ' ')` 정제 |
| set_para 후 리셋 안 함 | 이전 서식 잔류 | `Indentation=0.0, LeftMargin=0.0` 리셋 |
| insert_picture에 HWPUNIT | 이미지 거대해짐 | width/height는 mm 단위 |
| hwpxskill XML 생성 | "파일이 손상되었습니다" | **pyhwpx COM 사용** |

## 자주 쓰는 글꼴

`함초롬바탕` (본문), `함초롬돋움` (제목), `맑은 고딕`, `나눔고딕`, `바탕`, `돋움`

## 단위 참고

- `hwp.mili_to_hwp_unit(30)` → mm를 HWP 내부 단위로 변환
- A4: 210mm 폭, 좌우 30mm 여백 시 본문 150mm
- `insert_picture`의 width/height는 mm (HWPUNIT 아님!)
