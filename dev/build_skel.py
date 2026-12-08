"""새 문서 틀(SKEL)을 만든다. 원본: python-hwpx(Apache-2.0)의 hwpx/data/Skeleton.hwpx.
쓰는 법: python build_skel.py <Skeleton.hwpx 경로>  ->  skel_b64.txt
"""
import base64, io, re, sys, zipfile

src = zipfile.ZipFile(sys.argv[1])
buf = io.BytesIO()
with zipfile.ZipFile(buf, 'w') as out:
    for i in sorted(src.infolist(), key=lambda i: i.filename != 'mimetype'):
        if i.filename == 'Preview/PrvImage.png':
            continue
        data = src.read(i)
        if i.filename == 'Contents/section0.xml':
            s = data.decode('utf-8')
            s2 = re.sub(r'<hp:run charPrIDRef="0"><hp:t/></hp:run><hp:linesegarray>.*?</hp:linesegarray>',
                        '<hp:run charPrIDRef="0"><hp:t>@@1@@</hp:t></hp:run>', s, flags=re.S)
            assert s2 != s and s2.count('@@1@@') == 1
            data = s2.encode('utf-8')
        info = zipfile.ZipInfo(i.filename, date_time=(2026, 1, 1, 0, 0, 0))
        if i.filename == 'mimetype':
            out.writestr(info, data, compress_type=zipfile.ZIP_STORED)
        else:
            out.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
raw = buf.getvalue()
b64 = base64.b64encode(raw).decode('ascii')
lines = [b64[i:i + 100] for i in range(0, len(b64), 100)]
open('skel_b64.txt', 'w', encoding='ascii', newline='\n').write('\n'.join(lines))
open('skel.hwpx', 'wb').write(raw)
print(len(raw), len(b64), len(lines))
