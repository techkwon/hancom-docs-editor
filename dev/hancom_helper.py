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
