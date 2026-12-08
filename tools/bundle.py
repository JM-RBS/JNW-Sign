#!/usr/bin/env python3
"""รวมทุกไฟล์ใน src/ เป็น dist/Code.gs ไฟล์เดียว (วางในตัวแก้ไข Apps Script ได้เลย ไม่ต้องติดตั้งอะไร)"""
import json, pathlib
root = pathlib.Path(__file__).resolve().parent.parent
src, out = root / 'src', root / 'dist'
out.mkdir(exist_ok=True)
parts = ['// ===== Dealer e-Sign — ไฟล์เดียว (สร้างจาก tools/bundle.py ห้ามแก้มือ) =====\n']
for n in ['Code', 'Db', 'Auth', 'Dealer', 'Admin', 'Mail']:
    parts.append(f'\n// ---------- {n}.gs ----------\n' + (src / f'{n}.gs').read_text(encoding='utf-8'))
html = {n: (src / f'{n}.html').read_text(encoding='utf-8') for n in ['Admin', 'Dealer', 'Common', 'Stamp', 'Style']}
parts.append('\n// ---------- หน้าเว็บ (ฝังเป็นข้อความ) ----------\nvar HTML_ = ' + json.dumps(html, ensure_ascii=False) + ';\n')
(out / 'Code.gs').write_text(''.join(parts), encoding='utf-8')
print('wrote', out / 'Code.gs', (out / 'Code.gs').stat().st_size, 'bytes')
