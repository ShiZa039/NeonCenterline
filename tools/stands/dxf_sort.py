"""Стенд: порядок файлов при импорте DXF пачкой — DxfNameCmp (src/NeonTools.bas) в LibreOffice против того же
сравнения на Python: числа — по значению (2 раньше 10, 01 = 1), остальное — посимвольно без учёта регистра.
Запуск из корня репозитория:  python tools/stands/dxf_sort.py  ->  mismatches: 0 и порядок имён для глаза.
"""
import os, sys, functools
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'tools'))
import lo_stand as S


def cmp_py(a, b):
    a, b = a.lower(), b.lower()
    i = j = 0
    while i < len(a) and j < len(b):
        if a[i].isdigit() and b[j].isdigit():
            na = nb = ''
            while i < len(a) and a[i].isdigit():
                na += a[i]; i += 1
            while j < len(b) and b[j].isdigit():
                nb += b[j]; j += 1
            na = na.lstrip('0') or '0'
            nb = nb.lstrip('0') or '0'
            if len(na) != len(nb):
                return -1 if len(na) < len(nb) else 1
            if na != nb:
                return -1 if na < nb else 1
        else:
            if a[i] != b[j]:
                return -1 if a[i] < b[j] else 1
            i += 1; j += 1
    if i < len(a):
        return 1
    if j < len(b):
        return -1
    return 0


def vb(s):
    return ' & '.join(f'ChrW({ord(c)})' for c in s)


names = ['part_1.dxf', 'part_2.dxf', 'part_10.dxf', 'Part_3.dxf', 'part_01.dxf', 'a.dxf', 'a1.dxf', 'a10b.dxf', 'a2b.dxf',
         'деталь 7.dxf', 'деталь 12.dxf', 'x_100_2.dxf', 'x_100_10.dxf', 'x_99_5.dxf', 'z.dxf', '315.dxf', '42.dxf']
pairs = [(a, b) for a in names for b in names]
main = ['Sub Main', '    Dim g As Integer', '    g = FreeFile', f'    Open "{S.OUT}" For Output As #g']
main += [f'    Print #g, CStr(DxfNameCmp({vb(a)}, {vb(b)}))' for a, b in pairs]
main += ['    Close #g', 'End Sub']
L = S.run(S.module(S.proc('DxfNameCmp'), main, deps=False))
bad = 0
for (a, b), got in zip(pairs, L):
    if int(got) != cmp_py(a, b):
        bad += 1
        print('BAD', a, b, got, cmp_py(a, b))
if len(L) != len(pairs):
    print('строк', len(L), 'ждали', len(pairs)); bad += 1
print('порядок:', ', '.join(sorted(names, key=functools.cmp_to_key(cmp_py))))
print('pairs', len(pairs), 'mismatches:', bad)
sys.exit(1 if bad else 0)
