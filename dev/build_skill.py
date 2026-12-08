"""SKILL_template.md + hancom_helper.py + skel_b64.txt -> ../hancom-docs-editor/SKILL.md"""
import os
here = os.path.dirname(os.path.abspath(__file__))
rd = lambda n: open(os.path.join(here, n), encoding='utf-8').read()
t, h, k = rd('SKILL_template.md'), rd('hancom_helper.py').rstrip('\n'), rd('skel_b64.txt').strip()
assert '`' * 3 not in h and '"""' not in k
assert t.count('@@HELPER@@') == 1 and t.count('@@SKEL@@') == 1
out = t.replace('@@HELPER@@', h).replace('@@SKEL@@', k)
dst = os.path.join(here, '..', 'hancom-docs-editor', 'SKILL.md')
open(dst, 'w', encoding='utf-8', newline='\n').write(out)
print(len(out.encode('utf-8')), 'bytes')
