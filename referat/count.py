# -*- coding: utf-8 -*-
"""Подсчет знаков с пробелами в основном тексте (от «Введения» до конца «Заключения»)."""
import sys
from docx import Document

doc = Document(sys.argv[1])
body = doc.element.body
on, chars = False, 0
for el in body.iterchildren():
    tag = el.tag.split('}')[1]
    if tag == 'p':
        text = ''.join(t.text or '' for t in el.iter() if t.tag.endswith('}t'))
        style = el.find('.//{*}pStyle')
        is_h = style is not None and style.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', '').startswith('Heading')
        if is_h and text.strip() == 'Введение':
            on = True
        if is_h and text.startswith('Список использованной'):
            break
        if on:
            chars += len(text)
    elif tag == 'tbl' and on:
        chars += sum(len(t.text or '') for t in el.iter() if t.tag.endswith('}t'))
print(chars)
