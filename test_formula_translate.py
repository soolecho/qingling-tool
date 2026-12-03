# -*- coding: utf-8 -*-
"""公式翻译方案 benchmark：Translator(dest=) vs 自研 regex，验证两者一致。"""
import re
import time

import openpyxl
from openpyxl.formula.translate import Translator

SRC = r'C:\Users\Administrator\Desktop\15-zhuangJiQingLingTongBao\download\在途装机工单超时占比、延伸服务清理1025(3).xlsx'

wb = openpyxl.load_workbook(SRC, read_only=True)
ws = wb['全量工单']
formulas = {}
for row in ws.iter_rows(min_row=2, max_row=2, min_col=1, max_col=12):
    for c in row:
        formulas[c.column_letter] = c.value
wb.close()
print('模板行公式数:', len(formulas))
for k, v in formulas.items():
    print(f'  {k}: {v[:70]}')

# 自研 regex：只替换单元格引用的行号（列标+行号），不动函数名/字符串
REF = re.compile(r'(\$?[A-Z]{1,3})(\$?[0-9]+)')


def regex_translate(formula, dest_row):
    def _rep(m):
        return m.group(1) + str(dest_row)
    return REF.sub(_rep, formula)


# 1) 一致性验证：多种行号 + 全部 12 个公式
mismatch = 0
for r in (2, 3, 4, 17, 100, 999, 5000, 10919, 1048576):
    for col, f in formulas.items():
        a = regex_translate(f, r)
        b = Translator(f, origin=f'{col}2').translate_formula(dest=f'{col}{r}')
        if a != b:
            mismatch += 1
            print(f'  不一致 {col} 行{r}:\n    regex={a}\n    trans={b}')
print('regex vs Translator 不一致数:', mismatch)

# 2) 性能：2000 行 x 12 列
n = 2000
t0 = time.time()
for r in range(3, 3 + n):
    for col, f in formulas.items():
        Translator(f, origin=f'{col}2').translate_formula(dest=f'{col}{r}')
t_trans = time.time() - t0

t0 = time.time()
for r in range(3, 3 + n):
    for col, f in formulas.items():
        regex_translate(f, r)
t_regex = time.time() - t0

print(f'Translator: {n}行x12列 = {t_trans:.2f}s → 10918行约 {t_trans / n * 10918:.0f}s')
print(f'regex:      {n}行x12列 = {t_regex:.3f}s → 10918行约 {t_regex / n * 10918:.1f}s')

# 3) 样例展示
print('样例 row100 A列:')
print('  regex:', regex_translate(formulas['A'], 100))
print('  trans:', Translator(formulas['A'], origin='A2').translate_formula(dest='A100'))
