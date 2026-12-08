---
name: hancom-docs-editor
description: 한글 HWPX(.hwpx) 문서를 읽고 고치고(글자 바꾸기, 표 칸 채우기, 문단 추가·삭제, 새 문서 만들기), 한셀(.cell)·한쇼(.show)·ODT/ODS/ODP·엑셀·파워포인트 파일의 내용을 읽는 스킬. 사용자가 hwpx·한글 파일·한셀·한쇼·cell·show·odt 파일을 올리거나 "한글 파일 읽어 줘", "hwpx 고쳐 줘", "이 양식 채워 줘", "공문 날짜 바꿔 줘", "표에 이름 넣어 줘", "한셀/한쇼 파일 내용 알려 줘"라고 하면 이 스킬을 쓴다.
---

# 한컴 문서 읽기·편집 (HWPX · 한셀 · 한쇼 · ODF)

.hwpx, .cell, .show 파일은 첨부만으로는 내용이 보이지 않는다. 이 스킬은 **코드 실행(파이썬)** 으로
첨부 파일을 직접 열어 읽고 고친다. 이 스킬에는 따로 실행 파일이 없다. 아래 "도우미 코드"를 코드 실행에 그대로
붙여 넣어 쓴다(파이썬 표준 라이브러리만 쓰므로 설치할 것이 없다).

## 0. 시작 (매번)

1. 코드 실행을 켜고 첫 코드에서 첨부 파일 위치를 확인한다. 보통 현재 폴더나 `/mnt/data` 에 있다.
   ```python
   import os; print(os.getcwd(), os.listdir('.'), os.listdir('/mnt/data') if os.path.isdir('/mnt/data') else '')
   ```
2. 맨 아래 **도우미 코드**를 글자 하나 바꾸지 말고 그대로 코드 실행 칸에 붙여 넣고, 같은 칸 아래에 필요한 호출을 이어 쓴다.
   다음 칸에서 `NameError` 가 나면 도우미 코드를 다시 붙여 넣는다. 도우미 코드를 줄이거나 고쳐 쓰지 않는다.
3. 도우미 코드로 할 수 없는 일만 직접 코드를 짠다. 이때도 XML 을 ElementTree 로 다시 써서 저장하지 않는다
   (한글이 못 여는 파일이 될 수 있다).

## 1. 형식별로 할 수 있는 것

| 형식 | 확장자 | 읽기 `read` | 고치기 |
|---|---|---|---|
| 한글 | .hwpx | O (문단·표·글상자) | `replace` 글자 바꾸기, `fill` 표 칸 채우기, `add_para` 문단 추가, `delete_para` 문단 삭제, `new` 새 문서 |
| 한셀 | .cell (=.xlsx 구조), .xlsx | O (시트·칸·수식) | `replace` (글자 칸만), 결과는 .xlsx 로 저장 |
| 한쇼 | .show (=.pptx 구조), .pptx | O (슬라이드·발표자 메모) | `replace`, 결과는 .pptx 로 저장 |
| 오픈문서 | .odt .ods .odp | O | `replace` |
| 옛 한글 | .hwp | X → 한글에서 "다른 이름으로 저장 → HWPX"로 바꿔 올려 달라고 안내 | X |

- 옛 바이너리 형식(.hwp, 2010 이전 한셀·한쇼)이라고 나오면 한글·한셀·한쇼에서 새 형식으로 다시 저장해 올려 달라고 안내한다.
- **.ozd(오즈리포트)** 는 지원하지 않는다. 내용을 지어내거나 짐작해서 말하지 말고, 오즈 뷰어(OZ Viewer)에서 열어 XLSX 로
  저장해 올리면 이 스킬로 읽고 고칠 수 있고, PDF 로 저장해 올리면 (이 스킬 없이) 바로 읽을 수 있다고 안내한다(PDF 는 이 스킬로 고치지 못함). 한글 HWP 로 저장했다면 한글에서 다시 HWPX 로 저장해 올려 달라고 한다.

## 2. 읽기

```python
print(read('파일이름.hwpx'))
```
- HWPX 는 `[문단 N]` 목록과 `## 표 N` 목록이 나온다. 표·행·열 번호는 모두 **0부터** 센다. 칸 글자 속 ` / ` 는 줄바꿈이다.
- 사용자에게는 출력을 그대로 붙이지 말고 제목·본문·표를 보기 좋게 정리해서 보여 준다.

## 3. 고치기

**원칙**
- 원본은 그대로 두고 새 파일로 저장한다. 이름은 `원래이름_수정.hwpx` 처럼 짓고, 원본과 같은 폴더에 저장한다.
  같은 이름의 파일이 이미 있으면 오류가 난다. 방금 만든 결과를 다시 만드는 경우에만 `overwrite=True` 를 넣는다.
- **한셀(.cell)·한쇼(.show) 결과는 확장자를 `.xlsx`·`.pptx` 로 저장한다**(예: `replace('a.cell', 'a_수정.xlsx', …)`).
  .cell·.show 로 저장하면 내려받기 카드가 붙지 않는다. 내용 구조가 같아서 한셀·한쇼에서 그대로 열리며,
  사용자에게 "한셀/한쇼에서 열어 다른 이름으로 저장하면 .cell/.show 로 바꿀 수 있다"고 안내한다.
- 고치기 전에 반드시 `read` 로 실제 글자와 번호를 확인한다. 추측한 글자로 바꾸지 않는다.
- 여러 군데는 한 번의 `replace` 에 사전으로 모아서 바꾼다. 바꾸기와 칸 채우기를 둘 다 하면 `replace` 결과 파일을
  `fill` 의 원본으로 쓴다.
- 글자만 다룬다. 표 모양·쪽 설정은 건드리지 않는다. `replace` 로 바꾼 글자는 그 자리 글자 조각의 모양을 그대로 쓴다.

### 3-1. 글자 바꾸기 (모든 형식)
```python
print(replace('원본.hwpx', '원본_수정.hwpx', {'2024. 5. 23.': '2026. 12. 8.', '브라더 공기관': 'OO중학교'}))
```
- 결과의 `못 찾음` 은 그 글자를 찾지 못했다는 뜻이다. 글자가 서식 조각 여러 개에 걸쳐 있으면 못 찾는다
  → `read` 결과와 띄어쓰기까지 똑같이 맞추거나, 더 짧은 글자로 나눠 다시 바꾼다.
- 같은 글자가 여러 곳에 있으면 모두 바뀐다. 결과의 `바뀐 곳` 횟수(원본 기준)를 사용자에게 알린다.
- 여러 규칙은 원본 글자를 기준으로 한꺼번에 적용된다(바꾼 결과가 다른 규칙으로 다시 바뀌지 않는다). 긴 글자가 먼저 맞춰진다.

### 3-2. 표 칸 채우기 (HWPX)
```python
print(fill('원본.hwpx', '원본_수정.hwpx', [
    {'table': 0, 'row': 2, 'col': 0, 'text': '홍길동'},
    {'table': 3, 'row': 1, 'col': 0, 'text': '첫 줄\n둘째 줄'},
]))
```
- 번호는 `read` 의 `## 표 N` 과 `[R행 C열]` 을 쓴다. 병합된 칸은 왼쪽 위 칸 번호를 쓴다.
- 칸의 원래 글자는 모두 지워지고 새 글자가 들어간다. 새 글자는 칸의 첫 문단·첫 글자 조각의 모양을 따른다
  (칸 안에 여러 모양이 섞여 있었다면 한 모양으로 합쳐진다). `\n` 은 칸 안 줄바꿈이다.
- 같은 칸을 두 번 넣으면 오류가 난다.
- 칸 안에 표·그림·누름틀 같은 개체가 있으면 오류로 거절한다. 그때는 `replace` 로 칸 안 글자만 바꾼다.

### 3-3. 문단 추가·삭제 (HWPX, 본문의 맨 바깥 문단)
```python
print(add_para('원본.hwpx', '원본_수정.hwpx', 24, '새 문단 첫 줄\n새 문단 둘째 줄'))   # [문단 24] 바로 뒤에 넣음
print(delete_para('원본.hwpx', '원본_수정.hwpx', 26))                              # [문단 26] 을 지움
```
- 번호는 `read` 의 `[문단 N]` 이다(0부터). 구역이 여러 개면 `section=1` 처럼 구역 번호를 준다.
- 새 문단은 `after` 로 가리킨 문단의 문단 모양과 첫 글자 모양을 따른다. `\n` 마다 문단 하나가 된다.
- 표 칸 안·글상자 안의 문단은 넣거나 지우지 못한다(칸 글자는 `fill`, 나머지는 `replace`).
- 한 번 넣거나 지우면 뒤 문단 번호가 밀린다. 여러 군데를 고칠 때는 **뒤쪽 번호부터** 하거나, 매번 `read` 로 번호를 다시 확인한다.
- 쪽 설정이 든 문단(보통 첫 문단)과 마지막 남은 문단은 지울 수 없다. 표·그림이 든 문단은 오류로 거절한다.
  사용자가 그 표·그림까지 지우라고 분명히 말한 경우에만 `force=True` 를 넣는다.
- 한 호출이 파일 하나를 만든다. 여러 번 고칠 때는 앞 결과 파일을 다음 호출의 원본으로 쓰고
  (`_수정1`, `_수정2` …), 마지막 파일만 사용자에게 준다.

### 3-4. 새 문서 만들기 (HWPX, 글만 있는 단순한 문서)
```python
print(new('새문서.hwpx', '제목 줄\n\n본문 첫 문단\n본문 둘째 문단'))
```
- `new` 를 쓸 때만, 맨 아래 **새 문서 틀** 코드를 도우미 코드 뒤에 그대로 붙여 넣는다(다른 작업에는 필요 없다).
  "새 문서 틀이 깨졌습니다" 오류가 나면 틀 코드를 글자 하나 틀리지 않게 다시 붙여 넣는다.
- 틀의 기본 글꼴·크기로 된 글만 들어간다. 표·글꼴 크기·결재란이 필요한 공문·보고서는 새로 만들지 말고,
  사용자에게 양식 .hwpx 를 올려 달라고 해서 그 양식을 고친다(3-1 ~ 3-3).

### 3-5. 도우미로 안 되는 일
표 행·열 추가, 그림 넣기, 글꼴·문단 모양 바꾸기, 한셀 행·한쇼 슬라이드 추가·삭제는 하지 못한다. 억지로 XML 을
손대지 말고, 한글·한셀·한쇼에서 직접 하는 방법을 안내한다.

## 4. 마무리 (반드시)

1. `print(check('결과파일'))` → "구조 검사 통과" 가 나와야 한다(ZIP·XML 구조만 본 것이다).
2. `print(read('결과파일'))` 로 바뀐 곳이 맞는지 직접 확인한다.
3. 결과 파일을 사용자가 **내려받을 수 있게** 제공한다.
4. 무엇을 몇 곳 바꿨는지, 못 찾은 글자가 있었는지 짧게 보고한다. 하지 않은 일을 했다고 말하지 않는다.
5. 안내: "한글(한셀·한쇼)에서 열어 내용과 배치를 꼭 확인해 주세요. 글자가 칸을 넘치면 크기를 조금 손봐 주세요."

개인정보(학생 이름·연락처 등)가 든 파일은 요청한 작업에만 쓰고, 내용을 불필요하게 되풀이하지 않는다.

## 도우미 코드 (그대로 붙여 넣기)

```python
import os, re, zipfile, tempfile
import xml.etree.ElementTree as ET

def _loc(t):
    return t.rsplit('}', 1)[-1] if isinstance(t, str) else ''

def kind(path):
    head = open(path, 'rb').read(8)
    ext = os.path.splitext(path)[1].lower()
    if ext == '.ozd': return 'ozd'
    if head.startswith(b'\xd0\xcf\x11\xe0'): return 'old-binary'
    if not head.startswith(b'PK'): return 'unknown'
    with zipfile.ZipFile(path) as z: names = z.namelist()
    if any(n.startswith('Contents/section') for n in names): return 'hwpx'
    if 'content.xml' in names: return 'odf'
    if 'xl/workbook.xml' in names: return 'xlsx'
    if 'ppt/presentation.xml' in names: return 'pptx'
    return 'zip'

def _sections(z):
    s = [n for n in z.namelist() if re.fullmatch(r'Contents/section\d+\.xml', n)]
    return sorted(s, key=lambda n: int(re.findall(r'\d+', n)[0]))

def _ptext(p):
    out = []
    for run in p:
        if _loc(run.tag) != 'run': continue
        for t in run:
            if _loc(t.tag) != 't': continue
            out.append(t.text or '')
            for c in t:
                out.append({'tab': '\t', 'lineBreak': '\n'}.get(_loc(c.tag), ''))
                out.append(c.tail or '')
    return ''.join(out)

def _read_hwpx(z):
    lines, tables, ti = [], [], 0
    for si, name in enumerate(_sections(z)):
        root = ET.fromstring(z.read(name))
        lines.append('## 구역 %d' % si)
        for pi, p in enumerate([e for e in root if _loc(e.tag) == 'p']):
            nt = sum(1 for e in p.iter() if _loc(e.tag) == 'tbl')
            lines.append('[문단 %d] %s%s' % (pi, _ptext(p), ' (표 %d개 포함)' % nt if nt else ''))
            for d in p.iter():
                if _loc(d.tag) == 'drawText':
                    for q in d.iter():
                        if _loc(q.tag) == 'p' and _ptext(q).strip():
                            lines.append('    (글상자) ' + _ptext(q))
        for tbl in root.iter():
            if _loc(tbl.tag) != 'tbl': continue
            tables.append('## 표 %d (구역 %d, %s행 x %s열)' % (ti, si, tbl.get('rowCnt'), tbl.get('colCnt')))
            for tc in [c for tr in tbl if _loc(tr.tag) == 'tr' for c in tr if _loc(c.tag) == 'tc']:
                addr = next((e for e in tc if _loc(e.tag) == 'cellAddr'), None)
                span = next((e for e in tc if _loc(e.tag) == 'cellSpan'), None)
                sub = next((e for e in tc if _loc(e.tag) == 'subList'), None)
                if addr is None or sub is None: continue
                txt = ' / '.join(_ptext(q) for q in sub if _loc(q.tag) == 'p')
                sp = ''
                if span is not None and (span.get('rowSpan', '1'), span.get('colSpan', '1')) != ('1', '1'):
                    sp = '(병합 %sx%s) ' % (span.get('rowSpan'), span.get('colSpan'))
                tables.append('  [%s행 %s열] %s%s' % (addr.get('rowAddr'), addr.get('colAddr'), sp, txt))
            ti += 1
    return '\n'.join(lines + tables)

def _rels(z, part):
    d, f = part.rsplit('/', 1)
    rp = d + '/_rels/' + f + '.rels'
    if rp not in z.namelist(): return {}
    out = {}
    for r in ET.fromstring(z.read(rp)):
        tgt = r.get('Target', '')
        out[r.get('Id')] = tgt.lstrip('/') if tgt.startswith('/') else os.path.normpath(d + '/' + tgt).replace('\\', '/')
    return out

def _read_xlsx(z):
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')):
            ss.append(''.join((c.text or '') if _loc(c.tag) == 't' else
                              ''.join(t.text or '' for t in c if _loc(t.tag) == 't') if _loc(c.tag) == 'r' else ''
                              for c in si))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = _rels(z, 'xl/workbook.xml')
    out = []
    for sh in wb.iter():
        if _loc(sh.tag) != 'sheet': continue
        rid = next((v for k, v in sh.attrib.items() if k.startswith('{') and _loc(k) == 'id'), None)
        out.append('## 시트 "%s"' % sh.get('name'))
        part = rels.get(rid)
        if not part or part not in z.namelist(): continue
        for c in ET.fromstring(z.read(part)).iter():
            if _loc(c.tag) != 'c': continue
            t = c.get('t'); v = next((e.text for e in c if _loc(e.tag) == 'v'), None)
            f = next((e.text for e in c if _loc(e.tag) == 'f'), None)
            if t == 's' and v is not None: val = ss[int(v)]
            elif t == 'inlineStr': val = ''.join(e.text or '' for e in c.iter() if _loc(e.tag) == 't')
            else: val = v
            if val is None and f is None: continue
            out.append('  %s: %s%s' % (c.get('r'), val if val is not None else '', '  (수식 =%s)' % f if f else ''))
    return '\n'.join(out)

def _atext(root):
    paras = []
    for p in root.iter():
        if _loc(p.tag) == 'p':
            s = ''.join(t.text or '' for t in p.iter() if _loc(t.tag) == 't')
            if s.strip(): paras.append(s)
    return paras

def _read_pptx(z):
    pres = ET.fromstring(z.read('ppt/presentation.xml'))
    rels = _rels(z, 'ppt/presentation.xml')
    out = []
    ids = [next((v for k, v in e.attrib.items() if k.startswith('{') and _loc(k) == 'id'), None) for e in pres.iter() if _loc(e.tag) == 'sldId']
    for i, rid in enumerate(ids):
        part = rels.get(rid)
        if not part or part not in z.namelist(): continue
        out.append('## 슬라이드 %d' % (i + 1))
        out += ['  ' + s for s in _atext(ET.fromstring(z.read(part)))]
        for tgt in _rels(z, part).values():
            if 'notesSlide' in tgt and tgt in z.namelist():
                notes = [s for s in _atext(ET.fromstring(z.read(tgt))) if not s.strip().isdigit()]
                if notes: out.append('  (발표자 메모) ' + ' / '.join(notes))
    return '\n'.join(out)

def _read_odf(z):
    root = ET.fromstring(z.read('content.xml'))
    return '\n'.join(''.join(p.itertext()) for p in root.iter() if _loc(p.tag) in ('p', 'h') and ''.join(p.itertext()).strip())

NO_OZD = '.ozd(오즈리포트) 파일은 지원하지 않습니다. 오즈 뷰어에서 열어 엑셀(XLSX)로 저장해 올리면 이 스킬로 읽고 고칠 수 있고, PDF로 저장해 올리면 제미나이가 바로 읽을 수 있습니다(PDF는 이 스킬로 고치지 못함). 한글(HWP)로 저장했다면 한글에서 다시 HWPX로 저장해 올려 주세요.'

def read(path):
    k = kind(path)
    if k == 'ozd': return NO_OZD
    if k == 'old-binary': return '옛 바이너리 형식(.hwp/.xls/옛 한셀·한쇼)입니다. 새 형식으로 다시 저장해 주세요.'
    f = {'hwpx': _read_hwpx, 'xlsx': _read_xlsx, 'pptx': _read_pptx, 'odf': _read_odf}.get(k)
    if not f: return '지원하지 않는 형식입니다: ' + k
    with zipfile.ZipFile(path) as z: return f(z)

TOK = re.compile('<' + r'!--.*?--' + '>' + r'|<\?.*?\?>|<(/?)([\w.-]+:)?([\w.-]+)((?:"[^"]*"|\'[^\']*\'|[^\'">])*?)(/?)>', re.S)
ENT = {'lt': '<', 'gt': '>', 'amp': '&', 'quot': '"', 'apos': "'"}
BADCH = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')

def _unesc(s):
    def f(m):
        e = m.group(1)
        if e[0] == '#': return chr(int(e[2:], 16) if e[1] in 'xX' else int(e[1:]))
        return ENT.get(e, m.group(0))
    return re.sub(r'&(#[xX][0-9a-fA-F]+|#\d+|\w+);', f, s)

def _lines(text):
    return text.replace('\r\n', '\n').replace('\r', '\n').split('\n')

def _esc(s):
    if BADCH.search(s): raise ValueError('XML 에 넣을 수 없는 제어 문자가 들어 있습니다: %r' % s)
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def _parts(z, k):
    n = z.namelist()
    if k == 'hwpx': return _sections(z)
    if k == 'xlsx': return [x for x in n if x == 'xl/sharedStrings.xml' or re.fullmatch(r'xl/worksheets/[^/]+\.xml', x)]
    if k == 'pptx': return [x for x in n if re.fullmatch(r'ppt/(slides|notesSlides)/[^/]+\.xml', x)]
    if k == 'odf': return ['content.xml']
    return []

def _open(src, dst, overwrite=False):
    if os.path.abspath(src) == os.path.abspath(dst) or (os.path.exists(dst) and os.path.samefile(src, dst)):
        raise ValueError('원본과 다른 이름으로 저장하세요')
    if os.path.exists(dst) and not overwrite:
        raise ValueError('%s 가 이미 있습니다. 다른 이름을 쓰거나, 덮어써도 되면 overwrite=True 를 넣으세요' % dst)
    z = zipfile.ZipFile(src); n = z.namelist()
    if len(n) != len(set(n)): raise ValueError('ZIP 안에 같은 이름의 항목이 있어 고치지 않습니다')
    return z

def _xml(z, part):
    b = z.read(part); bom = b.startswith(b'\xef\xbb\xbf')
    if b[:2] in (b'\xff\xfe', b'\xfe\xff') or b'\x00' in b[:200]:
        raise ValueError('%s 는 UTF-16 등 UTF-8 이 아닌 인코딩이라 고치지 않습니다' % part)
    m = re.match(rb'\s*<\?xml[^>]*?encoding\s*=\s*["\']([\w.-]+)', b[3:] if bom else b)
    if m and m.group(1).lower().replace(b'_', b'-') not in (b'utf-8', b'utf8'):
        raise ValueError('%s 의 인코딩(%s)은 지원하지 않습니다(UTF-8 만)' % (part, m.group(1).decode()))
    s = b.decode('utf-8-sig' if bom else 'utf-8')
    if '<![CDATA[' in s or '<!DOCTYPE' in s: raise ValueError('%s 에 CDATA/DOCTYPE 이 있어 고치지 않습니다' % part)
    return s, bom

def _enc(s, bom):
    return (b'\xef\xbb\xbf' if bom else b'') + s.encode('utf-8')

def _save(z, dst, new):
    fd, tmp = tempfile.mkstemp(prefix='.hh_', dir=os.path.dirname(os.path.abspath(dst)))
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp, 'w') as out:
            out.comment = z.comment
            infos = sorted(z.infolist(), key=lambda i: i.filename != 'mimetype')
            for i in infos:
                data = new.get(i.filename) if i.filename in new else z.read(i)
                if i.filename == 'mimetype': i.compress_type = zipfile.ZIP_STORED
                out.writestr(i, data)
        z.close()
        os.replace(tmp, dst)
    except Exception:
        os.remove(tmp); raise

def replace(src, dst, mapping, overwrite=False):
    """mapping = {"옛 글자": "새 글자"}. 한 글자 조각(text 노드) 안에 있는 글자만 바꾼다."""
    if not mapping or any(not o for o in mapping): raise ValueError('바꿀 글자를 넣으세요(빈 글자는 안 됩니다)')
    for v in mapping.values(): _esc(v)
    k = kind(src)
    if k == 'ozd': raise ValueError(NO_OZD)
    z = _open(src, dst, overwrite)
    try: return _replace(z, k, dst, mapping)
    finally: z.close()

def _replace(z, k, dst, mapping):
    pat = re.compile('|'.join(re.escape(o) for o in sorted(mapping, key=len, reverse=True)))
    textel = {'p', 'h', 'span', 'a'} if k == 'odf' else {'t'}
    counts = {o: 0 for o in mapping}; new = {}
    for part in _parts(z, k):
        s, bom = _xml(z, part); pieces, pos, stack, changed = [], 0, [], False
        for m in TOK.finditer(s):
            seg = s[pos:m.start()]
            if seg and stack and stack[-1]['name'] in textel:
                t = _unesc(seg)
                def _sub(mm):
                    counts[mm.group(0)] += 1
                    return mapping[mm.group(0)]
                t2 = pat.sub(_sub, t)
                if t2 != t:
                    seg = _esc(t2); changed = True
                    para = next((x for x in reversed(stack) if x['name'] == 'p'), None)
                    if para is not None: para['changed'] = True
            pieces.append(seg); pos = m.end()
            name = m.group(3)
            if not name: pieces.append(m.group(0)); continue
            if m.group(1):
                top = stack.pop() if stack else {}
                pieces.append(m.group(0))
                if name == 'linesegarray' and 'i0' in top and len(stack) and stack[-1]['name'] == 'p':
                    stack[-1].setdefault('lsa', []).append((top['i0'], len(pieces)))
                if name == 'p' and top.get('changed') and k == 'hwpx':
                    for i0, i1 in top.get('lsa', []):
                        for i in range(i0, i1): pieces[i] = ''
                continue
            frame = {'name': name, 'i0': len(pieces)}
            pieces.append(m.group(0))
            if m.group(5):
                if name == 'linesegarray' and stack and stack[-1]['name'] == 'p':
                    stack[-1].setdefault('lsa', []).append((frame['i0'], len(pieces)))
            else:
                stack.append(frame)
        pieces.append(s[pos:])
        if changed: new[part] = _enc(''.join(pieces), bom)
    if new: _save(z, dst, new)
    return {'바뀐 곳': {o: c for o, c in counts.items() if c}, '못 찾음': [o for o, c in counts.items() if not c],
            '저장': dst if new else '(바뀐 것이 없어 저장 안 함)'}

ALLOWED = {'subList', 'p', 'run', 't', 'tab', 'lineBreak', 'linesegarray', 'lineseg'}

def _attr(tag, name):
    m = re.search(r'\b%s\s*=\s*["\'](\d+)["\']' % name, tag)
    if not m: raise ValueError('칸 주소를 읽지 못했습니다: ' + tag[:80])
    return int(m.group(1))

def fill(src, dst, cells, overwrite=False):
    """HWPX 표 칸 채우기. cells = [{"table":0,"row":1,"col":2,"text":"홍길동"}] (번호는 read 결과, 0부터)."""
    if kind(src) != 'hwpx': raise ValueError('fill 은 HWPX 만 됩니다')
    want = {}
    for c in cells:
        key = (c['table'], c['row'], c['col'])
        if key in want: raise ValueError('같은 칸이 두 번 들어 있습니다: %s' % (key,))
        want[key] = c['text']; _esc(c['text'])
    z = _open(src, dst, overwrite)
    try: return _fill(z, dst, want)
    finally: z.close()

def _fill(z, dst, want):
    done, new, ti = set(), {}, -1
    for part in _sections(z):
        s, bom = _xml(z, part); edits = []; stack = []
        for m in TOK.finditer(s):
            if not m.group(3): continue
            name = m.group(3)
            if m.group(1):
                top = stack.pop()
                if name == 'subList' and stack and stack[-1]['name'] == 'tc' and top['m'] is stack[-1].get('sub'):
                    stack[-1]['subclose'] = m.start()
                if name == 'tc' and top.get('key') in want:
                    top['end'] = m.end(); edits.append(top)
                continue
            info = {'name': name, 'm': m}
            if name == 'tbl': ti += 1; info['ti'] = ti
            if name == 'tc':
                info['tbl'] = next(x['ti'] for x in reversed(stack) if x['name'] == 'tbl')
            tc = next((x for x in reversed(stack) if x['name'] == 'tc'), None)
            if tc is not None:
                if name == 'cellAddr' and stack[-1] is tc:
                    tc['key'] = (tc['tbl'], _attr(m.group(0), 'rowAddr'), _attr(m.group(0), 'colAddr'))
                ix = max(i for i, x in enumerate(stack) if x is tc)
                insub = any(x['name'] == 'subList' for x in stack[ix:])
                if (insub or name == 'subList') and name not in ALLOWED: tc.setdefault('bad', name)
                if name in ('subList', 'p') and m.group(5): tc.setdefault('bad', '비어 있는 ' + name)
                if name == 'subList' and stack[-1] is tc: tc['sub'] = m
                if name == 'p' and 'p' not in tc and stack[-1]['name'] == 'subList': tc['p'] = m
                if name == 'run' and 'run' not in tc and 'p' in tc: tc['run'] = m
            if not m.group(5): stack.append(info)
        for e in sorted(edits, key=lambda e: -e['m'].start()):
            key = e['key']
            if 'bad' in e or 'sub' not in e or 'p' not in e or 'subclose' not in e:
                raise ValueError('표 %d %d행 %d열 칸에 글자 말고 다른 개체(%s)가 있거나 구조가 달라 채우지 않습니다. replace 를 쓰세요.'
                                 % (key + (e.get('bad', '구조'),)))
            seg = s[e['m'].start():e['end']]; off = e['m'].start()
            sub = e['sub']
            pm = e['p']
            rm = e['run'] if 'run' in e else None
            pre = pm.group(2) or ''
            rattr = rm.group(4) if rm else ' charPrIDRef="0"'
            body = ''.join('%s<%srun%s><%st>%s</%st></%srun></%sp>' % (pm.group(0), pre, rattr, pre, _esc(line), pre, pre, pre)
                           for line in _lines(want[key]))
            seg = seg[:sub.end() - off] + body + seg[e['subclose'] - off:]
            s = s[:off] + seg + s[e['end']:]
            done.add(key)
        if edits: new[part] = _enc(s, bom)
    miss = [k for k in want if k not in done]
    if miss: raise ValueError('이 칸을 찾지 못했습니다(표, 행, 열): %s - read 로 번호를 다시 확인하세요' % miss)
    _save(z, dst, new)
    return {'채운 칸': len(done), '저장': dst}

PLAIN = {'run', 't', 'tab', 'lineBreak', 'linesegarray', 'lineseg'}

def _top(s):
    """구역 XML 의 맨 바깥 문단 목록(read 의 [문단 N] 과 같은 순서)과, 쓰인 문단 id 를 찾는다."""
    ET.fromstring(s.encode('utf-8'))
    paras, ids, stack = [], set(), []
    for m in TOK.finditer(s):
        name = m.group(3)
        if not name: continue
        if m.group(1):
            top = stack.pop()
            if top.get('top'): top['end'] = m.end(); paras.append(top)
            continue
        if name == 'p':
            i = re.search(r'\bid\s*=\s*["\'](\d+)["\']', m.group(4))
            if i: ids.add(int(i.group(1)))
        info = {'name': name, 'm': m}
        cur = stack[1] if len(stack) > 1 and stack[1].get('top') else None
        if cur is not None:
            cur['kids'].add(name)
            if name == 'run' and len(stack) == 2 and 'run' not in cur: cur['run'] = m
        if name == 'p' and len(stack) == 1:
            info.update(top=True, start=m.start(), kids=set())
            if m.group(5): info['end'] = m.end(); paras.append(info)
        if not m.group(5): stack.append(info)
    return paras, ids

def _mkparas(base, lines, used):
    pm = base['m']; pre = pm.group(2) or ''; out = []
    rattr = base['run'].group(4) if 'run' in base else ' charPrIDRef="0"'
    for line in lines:
        n = max(used | {0}) + 1
        if n >= 2 ** 31: n = 1
        while n in used: n += 1
        used.add(n)
        a = re.sub(r'\bid\s*=\s*(["\'])\d*\1', 'id="%d"' % n, pm.group(4), count=1)
        a = re.sub(r'\b(pageBreak|columnBreak)\s*=\s*(["\'])\d*\2', r'\1="0"', a)
        out.append('<%sp%s><%srun%s><%st>%s</%st></%srun></%sp>' % (pre, a.rstrip(), pre, rattr.rstrip(), pre, _esc(line), pre, pre, pre))
    return ''.join(out)

def _edit(src, dst, section, fn, overwrite):
    if kind(src) != 'hwpx': raise ValueError('HWPX 만 됩니다')
    z = _open(src, dst, overwrite)
    try:
        secs = _sections(z)
        if not 0 <= section < len(secs): raise ValueError('구역 번호 %d 가 없습니다(구역 %d개)' % (section, len(secs)))
        used = set()
        for p in secs: used |= _top(_xml(z, p)[0])[1]
        s, bom = _xml(z, secs[section])
        paras = _top(s)[0]
        s2, info = fn(s, paras, used)
        ET.fromstring(s2.encode('utf-8'))
        _save(z, dst, {secs[section]: _enc(s2, bom)})
        info['저장'] = dst
        return info
    finally: z.close()

def add_para(src, dst, after, text, section=0, overwrite=False):
    """HWPX 의 [문단 after] 바로 뒤에 새 문단을 넣는다(그 문단의 모양을 따름). text 의 줄바꿈마다 문단 하나."""
    lines = _lines(text)
    for line in lines: _esc(line)
    def fn(s, paras, used):
        if not 0 <= after < len(paras): raise ValueError('문단 번호 %d 가 없습니다(문단 %d개)' % (after, len(paras)))
        b = paras[after]
        return s[:b['end']] + _mkparas(b, lines, used) + s[b['end']:], {'넣은 문단 수': len(lines), '넣은 자리': '문단 %d 뒤' % after}
    return _edit(src, dst, section, fn, overwrite)

def delete_para(src, dst, para, section=0, overwrite=False, force=False):
    """HWPX 의 [문단 para] 를 지운다. 표·그림 같은 개체가 든 문단은 force=True 일 때만 지운다."""
    def fn(s, paras, used):
        if not 0 <= para < len(paras): raise ValueError('문단 번호 %d 가 없습니다(문단 %d개)' % (para, len(paras)))
        b = paras[para]
        if 'secPr' in b['kids']: raise ValueError('문단 %d 에는 쪽 설정(secPr)이 있어 지울 수 없습니다. 글자만 지우려면 replace 를 쓰세요' % para)
        if len(paras) == 1: raise ValueError('마지막 남은 문단은 지울 수 없습니다')
        extra = sorted(b['kids'] - PLAIN)
        extra = [n for n in ('tbl', 'pic', 'rect', 'ellipse', 'line', 'container', 'equation', 'ole', 'ctrl', 'fieldBegin') if n in extra] or extra[:5]
        if extra and not force:
            raise ValueError('문단 %d 에는 글자 말고 다른 개체(%s)가 있습니다. 함께 지워도 되면 force=True 를 넣으세요' % (para, ', '.join(extra)))
        return s[:b['start']] + s[b['end']:], {'지운 문단': para, '함께 지운 개체': extra}
    return _edit(src, dst, section, fn, overwrite)

SKEL = ''  # 새 문서 틀. new() 를 쓸 때만 스킬의 "새 문서 틀" 코드를 붙여 넣어 채운다.

def new(dst, text, overwrite=False):
    """글만 있는 새 HWPX 를 만든다. text 의 줄바꿈마다 문단 하나."""
    import base64, io
    if not SKEL: raise ValueError('새 문서 틀(SKEL)이 비어 있습니다. 스킬의 "새 문서 틀" 코드를 먼저 붙여 넣으세요')
    if os.path.exists(dst) and not overwrite:
        raise ValueError('%s 가 이미 있습니다. 다른 이름을 쓰거나, 덮어써도 되면 overwrite=True 를 넣으세요' % dst)
    lines = _lines(text)
    for line in lines: _esc(line)
    try:
        z = zipfile.ZipFile(io.BytesIO(base64.b64decode(''.join(SKEL.split()), validate=True)))
        if z.testzip() or 'Contents/section0.xml' not in z.namelist(): raise ValueError('bad')
        s, bom = _xml(z, 'Contents/section0.xml')
        if s.count('@@1@@') != 1: raise ValueError('bad')
    except Exception:
        raise ValueError('새 문서 틀(SKEL)이 깨졌습니다. "새 문서 틀" 코드를 글자 하나 틀리지 않게 다시 붙여 넣으세요')
    paras, used = _top(s)
    more = _mkparas(paras[0], lines[1:], used)
    s = s[:paras[0]['end']] + more + s[paras[0]['end']:]
    s = s.replace('@@1@@', _esc(lines[0]), 1)
    ET.fromstring(s.encode('utf-8'))
    _save(z, dst, {'Contents/section0.xml': _enc(s, bom)})
    return {'만든 문단 수': len(lines), '저장': dst}

def check(path):
    with zipfile.ZipFile(path) as z: return _check(z)

def _check(z):
    bad = z.testzip()
    if bad: return '깨진 항목: ' + bad
    n = z.namelist()
    if 'mimetype' in n and (n[0] != 'mimetype' or z.getinfo('mimetype').compress_type != zipfile.ZIP_STORED):
        return 'mimetype 이 맨 앞·비압축이 아닙니다'
    for x in n:
        if x.endswith(('.xml', '.rels', '.hpf')): ET.fromstring(z.read(x))
    return '구조 검사 통과 (ZIP·XML 구조만 본 것. 실제 모양은 한글·한셀·한쇼에서 확인 필요)'
```

## 새 문서 틀 (`new` 를 쓸 때만, 도우미 코드 뒤에 그대로 붙여 넣기)

빈 한글 문서 틀이다(python-hwpx 의 Skeleton.hwpx, Apache-2.0, 에서 가져와 줄였다).

```python
SKEL = """
UEsDBBQAAAAAAAAAIVyC8EFHEwAAABMAAAAIAAAAbWltZXR5cGVhcHBsaWNhdGlvbi9od3AremlwUEsDBBQAAAAIAAAAIVycjEu+
5AAAADYBAAALAAAAdmVyc2lvbi54bWxNT1tLwzAU/iuH8+yaZFMYZd2QXZggq3S6PkrWZm00TUqTtvrvzaIw4Tx85/JdzmL11SgY
RGel0QmyiCIIXZhS6irBt9fdZI5gHdclV0aLBL+FRVgtF/UQ79e70y8RvIi2cT0kWDvXxoSM4xjV3As1UWGiz47UY9soMqWMkT83
BMcr4R7bVsmCu+Cfp9nmJUvX2+MxzRAa/mG6BB88kvqK2BUVnQno3EtVHvrmLPzG5zY2jH2W0+0fz+X/HfYhFKSXiywE+K7qVTi5
cWZ3QEOxezqH/Okwmz5vc6lLM9p3RpEsfwBQSwMEFAAAAAgAAAAhXLlrgEcRDAAAgaYAABMAAABDb250ZW50cy9oZWFkZXIueG1s
7V1bb9vIFf4rBPdl+xCLpO7GOgtZlmMlshRYcrN5STCiRiLXJIdLjuJ4FwVSbAss0If2IQEW7T40aNFmgwUatH0IivYPrZz/0LmQ
FMXQlJjNWoo99oM5nNt3zpnz8cxwxvzk08e2JT2Cnm8iZ0dWtxRZgo6ORqYz2ZGPB/s3arLkY+CMgIUcuCOfQV+WPr35iWFsGxCM
JFLd8bcNsCMbGLvbhcLp6emWAUgT9paOtk68gnHq2lZBU1S1AFxXDmu4K9VwgQcmHnCNeT1VWaFmJaWmv1KPPtQx0UVUS1+plo48
GFUxVqpC1Tevsho4w/Qx8s6iavZKtWzgY+jdcMFkjtEdX1zV1w1og6BHdxzWGc1V4U49awt5k8JIL0AL2tDBfkHdUgthWZRo3xy5
Y1ZBU5RqgeTOSyLyVzeAh1cy67x4JMqpO3VMTO+t1MLBqXtMyjdJ+bAJ6E6HmXD9sKSOnLFJPGPqOdsI+Ka/7QAb+ttYJyJDZ4T0
KVXGdrz0NvOqmI+ViUtBvekQiVWZudIQTkynO7UlaiN6VxojhB2EeYI0HF27ps7+4qHF876YAswblgusMQ+OO2ScsOsxcvAY6NCX
TAxt1mVVXsiRLEBd/aDRvXXcof06mBXT5sUkc7QjExFo8R35zbMX5//+Zvb8h9nvf3f+pycEyZlLbg8G+7Jk+i17CEcjyCqwBmhu
2xkjUts2rbMBK7zfbAwe3uoNDtpNWTqF5sQgPVaIcB5ykcfFKckS0R/2yOBlvfvYQyfwl8AzI3kl4Nl9fGZxzVgQk2E+Rp7NkrY5
skyHZz0+CPpgOioEci0KqL4t4Kunb75+9kELWIhZOs3sncag3RVWv2ZWJ85+uyGsfs2sfrtxt9Ft9VvC8NfM8ARh60hY/ZpZvX//
cLcnIrrrZvbjvvD1K270eMrn80fkjaC3b1pWbKIXmH6eF+oHGx6EexysAUbolF3qZN4KvQ6D0u11SZgw9CA4aULL6kO6moIhzwwU
5lvANwKl8vJNDxHJ+SAz/Saa0gZpis9Lh0A/6eetZMEx3mUSLNQ6NUfYIKW2VMm2qQEsRCp9pLCfcB5MVfmOdTFy37HmEGGM7Hes
PDLBBDnACir2e5323go1CwtmTrO6Jqx+5axu6NtjYt9db+obLHVqOizBCLDJyzvIgbJkAKwbwZ2P6uyHkJLl0nXbYAQtNJYcUItp
zjl0we0u4UFIeDBlfYlnh88cI+Q1il3C8DFuLsrDxuQi6KkP9wnL9V1G5wq7cQd6DluapjXO7EPgnUTjNsLX3juC44VHH0kTHTiT
KV8zswgzc2ImNz8H7Opz4AIH+pyHETbocFRZJ0PEa5HuvdgqG2X3eaNUhLBZeh02TK9jTdNk2LiixJpXlKiDaFz4RHIibNTJvIt5
BwvNzxuPNR01HHkItPpf/rzI0XjsQ/y+gU8dYmD6rFzwMDJwYl6T6mDkkWyeQDTFYWFeM7UsKZXsImiEkeZC12EDTYX+EhmY2J9R
TYSJ+ywRcDT3iaR7qBvlHu9rkAn3EO7xXtxDm7tHXXiH8A7hHXHvKG6Sd4jQSnjHRnlHSTw73od33ChHfdDLoAt6Oe+BpoIO6GXY
Pr3mzZMr4SSb6CTl2PyjkvQSrVUt7ZaFl4hnyHV1j0rMPVTxEBHucd3do/DW4i9fPAfDtOXgojzPDVeDwRSjARh24BjH00fcy6LV
+KiKmqiiLq+iLeslesO2gJu14kztIfTI2I2JEWzUjLJCXD5mO1eDtyP0hckB3RYd3GZv+x5BPskBljkhg6jT2h+wsdF2fHyPL/IH
ArXJEOGd8dX/xujzafBWkZJOj9mEv5m82zpqtrqDeAZ5kpOCBOE+8mxAknvtW21SgtsqoJWSVi/VK1WtXqYZUD8BQ4u/3XmgbjF9
hDIsEUhbg0B8k+rD/v1Op7Hbaa0umpZLtOLm26r4izwClT4kW5VyiVbeeFt9/KCcS6LKB2Ssjx9UcslWXYNszfZRs9Pae5jDaoTs
H1TzyFVbo1zvZDsqYS2PhPX1jcrbjcPeqiOysOwxrKxBjqPeYaP7sH/Y6HRWtU4Qm0ThRiLpR2KmhVxaLBqZB10szgn6VdieJSJk
EL7SWQbd5hFuP6JxrAPcAbrlhXHO1HU96Pu0VJfB8HkzFHWwkYOqYM8kIWVncMQRMFVLBvLML0kPgBjg9nF/0N6/z87DYFOnt3Yb
/VanHUWq9FwUDbDioao5CmEHdoz2XdDNKn2IMa3BEh0aqt8js6kd+U6rdffhvd7RXrCppYucWO7uUatxJ8gmVkanPc8l0T3r5QRC
956JjS6RKLpBRedC01M6u7TFXThGHlchDbvvecANGg7w0dHUDyZCsOGbwGkF8z+eIqoMhXG3/VN6jIld6sCHEvnrwS+mpgdHN9gx
Iz6XzHnGieGwgTcxHbZLxHQwGdzSI2BNg4kpKUmc7d7d4y4hSL6xhG7AWVKEbbRZUoYMmUdLijhExVlFCnH0xjZVc6hQvOiBQSNq
Jb0ZrlSm3REcg6mFhWZCzUQKKcSHYbjnJ21xIpggRpMrnoymY0F6gNxYapdtkgrZx4E6L0oogjjRIZMk2o4UsleSyFRBZEkii+UK
HsvwVrWsCCq7SDlFRRFsdulspi2ymRpnM22j6ax3PGB5gtHWyWiKYLQLlaMJRlsDoxWvIKOpgtEui9E0wWgXK6ckGG0NjFa6goym
CUa7LEYrCka7WDkVwWhrYLTyFWS0omC0y2K0kmC0i5VTE4y2BkarXEFGKwlGuyxGKwtGy15kFJR26ZRWvYKUVhaUdlmUVhGUlkFp
4t3AOiitdgUprSIo7bIorSooLYPSxMuBdVBaXWxHE/tqr8nu0bLYV5tXMx/QvlpxQkAEZmnuekMtqlfQZYvvh8xuaBXtOmnnAyK0
jTkpwA+aibhMxGUbTWWCxjaSxjbniIDgsWvJY3SxfLnDFpVrenhTK62inooilsxCRkscEdBEYCYIbcPCj6oijqJfpBu1JLgs4rKS
4DLBZe/0vk5VBJ1lnAPTFMFoa2G0smA0wWgb77IfHqOVSoLR1sNoWYcDNurN5vt0baqACeEZQ861na2WOf5X59zMISLeyP7cXFwX
W+UyQm9xRmstPFwVPLwyD9cFD1+Vf9AkiDjrn70IIr58Iq4JIl6ZiKuCiK8CEdcED2c8pcS/YVkLD4vDI4LPNv51b00Rp0cuXGat
KNf4AEnhrU9QBJ8rO7MWvkYRfAGM3Y8+RsH10DhqyBJ1ox159urpm6+f/fj6CXFDZ9Jl97r0AxoW9W3aS4wm49/QoN/aIDbp0+bn
tyzgTNp7dAZWIjqxkH5Cv8Yx56g5GjUVzb9ez354HYOyi0ZnCSDqciBqHiBaGpAfX313/senkhqD0gu+8aYm8GjL8Wh58BQz8Ggp
eLQEnuJyPMU8eEoZeIopeIoJPKXleEp58JQz8JRS8JQSeMrL8ZTz4Klk4Cmn4Ckn8FSW46nkwVPNwFNJwVNJ4Kkux1PNg6eWgaea
gqeawFNbjqeWB089A08tBU8tyT8rAKrnYkIlA1E9BVE9iWiFIaTmI2c1ixSVNFZUkqBWGEdqLqJWI6ZuHjSOQlDnL/8nzf75zZtv
44+NuyQqlXhovuQxpv7Ux1gxFdRff/M2KBo0rwbqJz9bUzl79uL17G8/zP7+hxgm+rmut+DUE3C0FMvlomz1As7+9flf/hsDs48Q
dhCGyZGUVE8xBU8uylZTOXv2j9eLeFrO6F3h5GJsNZWyZ98/nb18EYNzCG2UxJIMhkopWHKxtZpK1+evXsyeP5HO//zd7OX3MUiD
XlM64HPUJLJkWFROQZaLt9V6BjI1ASoZpKnJqKiSAicXa2tKBhwtAScZo6ml5XC0XC6vqRlwigk4yRBNLa8AJ19QnRpVn//n+flv
v42BaQIXm8hJwqmvEFIvi6kL0ZyIX3tw3DF9Ps3Vke0CbA4tuIf0qU3nuZhMtyAmc6qJB2w2H9QU9TM+hbLAGZriZlDJtEx8Fn6b
+a2GWIUR0ntMsHAiemI6Y0SEpB875GsmbceAnomDFSfOe7F7QfuLDdkQgwGY3PxKpuqUt2X5V3zSG9xnn2L2gH5ClDeBTeSMzYk0
tsDEJ+5XCduka0o3/w9QSwMEFAAAAAgAAAAhXF8Or7ViBAAAxgwAABUAAABDb250ZW50cy9zZWN0aW9uMC54bWzdV01v4zYQ/SuC
euohluQ4iddYZ5P4IzbgSEZsJ2gvAS1RErsSyZJUHO+v75CUZGfbLHwoWrS5SMPwvZl5nBnKn7+8lYXzioUkjA7doOO7DqYxSwjN
hu5mPT3ru45UiCaoYBQP3T2WrvPl+nMuBxLHDqCpHORo6OZK8YHn7Xa7To6AoezErPNVePmOl4XX9YPAQ5y7DYKfhOBIoEwgnh9w
gX8C8vIvkPIkj5CUAilaVHwSKmYCt5D8JEiOUXKAnBZcTqRiYt/CypNQJZIKizOOskOMPP0YKuMcl6j2yNMGkxyk4JUoOkxkXhJ7
uMAlpkp6QSfwmr3sO36S8NQAur5/5cF/DzsZPOMcCXXSsR62t6nseEWJ0msnMcx2fAP7R7C/ocC82v4wXNnsjBlNCTRGJeiAIUnk
gKISy4GKIWVMExZXWozB8e6BbipoGD7gDkmGLnSYLs6lmI8fcWpsqfYFPpj6pO4ERl+NFbOiKunBLrHIsOExpKKijk7+iM+sQyEv
hXHoOgq/qTERtrSH7ix6nP8ahevbBbjmKMYj4wJqMAjOe7AdbVeKQYf2fd9vzSdUDN3e8YrWEdiel5twvnYdVqmCULzKEW+SCXS4
JTte8m04T1goEqPimSQqn0Ev2NxMqS4h/xFVbSqZIImjqe9FLaBOuDV2jGYZ+41MmSiRQXlWAQVlElal0XOlDRlB9nfRemY1tmKT
2Aa1LcwT/14hK1PD80ok2ZKCqL2TkwRPiZBKR4yFAbRrU8bU92sPbUJmfcuEga1m0fPL7QL0T0lRHNstUmMg+Pd0k5Kr/YJQyyZz
ttMGbNtaxzbgol0zwjsCGynWe47riqqoutub94To6R7XhLVi79i0UlBJBdwBMkaa4nk+nix+AeH12Q3di08XXbglckyyHOTv94L+
petklYLMrc/FZLp+iULAGMYSiYxQJ6817HUvuiBErZ61LNoEVeBUs174UJmidmEMU6IXl5d9ratSrKzBELbXxm0cau4Q6GsTVYpB
lrZeHGVCHM/vdQ1XEouRGSVQGQKn5K2xZJW21s/a5DIWhB/VGwUP+jggYpppYc6g/C37KlrMx61gfifoOmVpWpsB3U+++TuiWUFX
wg3sbLHaYUx17NCd3f45pIoLe+o69yvXQVv2iq0NsjQc5gw1g/U/gm6fh5tos3IdinemroLmfAuYAHpqOeZt6E5uR7OXUbTYPITa
HcVI5Wto2TpT78+CwuT7F+QNepefuue93t8rsv+PSByOX6LpyzgabR4m4fojmd/raq4FM0CmMDRqt3aabdvlw+DVU/aunjfL2+Xk
0a07bk4lzBOTqW264wWguIWrpoEYxyxNJVZ1Iwa94KptRGuYRrSvTSMa66gRD3F/nMrkaRL+T1KJxuP/WCZe88lgyGMlbHbQPIev
CJNaOHle1ZEXaA93vh3vps9G+mIxeUr4LFp9a1/vET8qa8vu2Y+XH37EqOubm+DmxuxVRxCTgX6YXyHXfwBQSwMEFAAAAAgAAAAh
XKyFohQEAAAAAgAAABMAAABQcmV2aWV3L1BydlRleHQudHh04+UCAFBLAwQUAAAACAAAACFclVn1ZcUAAAAXAQAADAAAAHNldHRp
bmdzLnhtbHWPTUsDMRCG/0qYu5uuB5Gw2SIW0VvxA89DdmpCk0lIpq7+e1Px0IvHgXnf93mm7VeK6pNqC5ktjMMGFLHLS+APC2+v
D1e3oJogLxgzk4VvaqC28+TRPL7v70qJwaH08AuJ9JDqfdyMRwtepBit13UdPPbONLg8HKv2a0lRX2/GUWMp8JdwmQ+hb54qm4wt
NMOYqBlxJhfiJbtTIhZz+W3OvL8s91hJ9rmFM4qKocnT7pkOFrpPwYoXV27d8wb0POn/JOYfUEsDBBQAAAAIAAAAIVwnlsLdCQEA
AGMDAAAWAAAATUVUQS1JTkYvY29udGFpbmVyLnJkZrWTy26DMBBFf8Vy1niASlVBgSyKUJdVHx/gmimggI08poS/rxOySRRVSpsu
/Zhzj6/k9WbXd+wLLbVGZzwSIWeolalaXWf8/a0MHjgjJ3UlO6Mx4zMSZ5t8bavP9KUomR/XlPpVxhvnhhRgmiYx3Qlja4iSJIEw
hjgO/I2AZu3kLtC04gugQFK2HZzPZvu1/DCjy7g/1RSmjaRnad0xwu+cRDTSa/ZCGbG10ExD30EcRvfQo5MwbOsVPyAtkhmt8uaP
RjvUjqBBWaEVHsshX8OZyI9mlxjLgJsHPAu8RvbpwCvbDq92+ue2CNU+MfxbXyeUmzT2uhB/W9kNDAqjxt6/7nI8HH9I/g1QSwME
FAAAAAgAAAAhXHQsjGJ8AgAAagcAABQAAABDb250ZW50cy9jb250ZW50LmhwZq2Vz3LTMBDGX8Wjuy07pZR6mvRQhuHCrb1wU6V1
JGJLQpLr5l5meIAeOnS48Ri8UcM7sI7ruCRt8DBcbEv+vt+u/qx0cnpdldEVOK+MnpIsSUkEmhuh9HxKLs7fxW9I5APTgpVGw5Qs
wZPodHZibJFbxhdsDhEitM8lmxIZgs0pbZomkQwxVcJNsnBUNrYq6STNMsqsJb3DjnJY5tjcMSsHX5aOcL5+xulHRfTAA87HxsVH
ubhxsLHIURYJTAyWcclJ5YNxy42tGuWqmA/gYovrNUxj8bLVcwkVe4xoi94jhqmwtSsT4+ZUcAolVKCDp1mS0V5rtvhK2GJtmKTp
EcW/g9Lgm0vmwqhlHeSboTS21iq0faMI7xt7gfoz1PcIsPXl3nR9r+RGFwqro3Y6N8wrn2tWgc8DxyGDFobX7WTkT9X5urI2dUYi
TPdzDbESqFSFAtd2KoHPrrYqCEywwLpWUKEE2n2XTM9rXMbZwpzQPzo2xqhNaEq4A4ZbhUSYQ8A4UxLgOpCZX+ogISgeF+o61A5i
VgdpXIdrATsoX19+wqLYRtEdoQDPnbJd+fxNXOKm9OwKLpf/I8ezdrgg3uJjBzdJJ4dxehxnR+fpq/xgkh+mH/egPuABiIsyinWQ
Zwf7WOIlxsOXm+h4dX8bZUer7z+j1de71bfb9dfdj1/3N1HW5bkHvYBlY5x4ZqLp7h6qmFYF+NC1VIBqvd/aIwhwj0gHWK5nHcjT
rjvBPUyiCoRicVhaDInHd6k4a9eXtj/pFu7x6Ex3gP2Pf0GGgNeR75F9exSJ7g7dW6VhiIFMDLMm93NRoqA9SdrLjj6rHIa5paVP
ItAnl+TsN1BLAwQUAAAACAAAACFcH5gl1AMBAADbAQAAFgAAAE1FVEEtSU5GL2NvbnRhaW5lci54bWx9Uc1qAjEQfpWQa9mM9lSC
q0ip0EOLB/sAITu6wfyRzO7q23fEVrBQb5PJfH8zi9UpeDFiqS7FVs7VTAqMNnUuHlr5tds0L1JUMrEzPkVs5RmrFKvlItm9timS
cRGLYJJYNfdaOZSok6mu6mgCVk1Wp4yxS3YIGElfR29Q+YPtM2N7oqwBpmlSvWEXQdmkjgWq7TEYeJ7N58CD8ipfUqK981jvn2I/
eN9kQ30rX1mGRSvYa6EuaBGwc6ahc+Y8JmfvrCGOD/2UwwVpj+aAT+xLwv/U24Kjwwm2ZdzhiRSd6J6ZuAvZc8pHNB9vu3Xz/rmB
20ZU6R545M9fZ/BnCXB3k+U3UEsDBBQAAAAIAAAAIVxvK+BccQAAAIYAAAAVAAAATUVUQS1JTkYvbWFuaWZlc3QueG1sNY1LCsMw
DAWvIrTvbxdEnOx6gvYAxlaKIX4qkVPa2yeldPuYmdeP7zrTSxcvhsCX45lJkSwXPALfb9dDx+QtIsfZoIE/6kzj0FuepEaUSb3R
3oDLPgVeF4hFLy6IVV1aEnsqsqW1Kpr80L8p38PTsAFQSwECFAAUAAAAAAAAACFcgvBBRxMAAAATAAAACAAAAAAAAAAAAAAAgAEA
AAAAbWltZXR5cGVQSwECFAAUAAAACAAAACFcnIxLvuQAAAA2AQAACwAAAAAAAAAAAAAAgAE5AAAAdmVyc2lvbi54bWxQSwECFAAU
AAAACAAAACFcuWuARxEMAACBpgAAEwAAAAAAAAAAAAAAgAFGAQAAQ29udGVudHMvaGVhZGVyLnhtbFBLAQIUABQAAAAIAAAAIVxf
Dq+1YgQAAMYMAAAVAAAAAAAAAAAAAACAAYgNAABDb250ZW50cy9zZWN0aW9uMC54bWxQSwECFAAUAAAACAAAACFcrIWiFAQAAAAC
AAAAEwAAAAAAAAAAAAAAgAEdEgAAUHJldmlldy9QcnZUZXh0LnR4dFBLAQIUABQAAAAIAAAAIVyVWfVlxQAAABcBAAAMAAAAAAAA
AAAAAACAAVISAABzZXR0aW5ncy54bWxQSwECFAAUAAAACAAAACFcJ5bC3QkBAABjAwAAFgAAAAAAAAAAAAAAgAFBEwAATUVUQS1J
TkYvY29udGFpbmVyLnJkZlBLAQIUABQAAAAIAAAAIVx0LIxifAIAAGoHAAAUAAAAAAAAAAAAAACAAX4UAABDb250ZW50cy9jb250
ZW50LmhwZlBLAQIUABQAAAAIAAAAIVwfmCXUAwEAANsBAAAWAAAAAAAAAAAAAACAASwXAABNRVRBLUlORi9jb250YWluZXIueG1s
UEsBAhQAFAAAAAgAAAAhXG8r4FxxAAAAhgAAABUAAAAAAAAAAAAAAIABYxgAAE1FVEEtSU5GL21hbmlmZXN0LnhtbFBLBQYAAAAA
CgAKAHsCAAAHGQAAAAA=
"""
```
