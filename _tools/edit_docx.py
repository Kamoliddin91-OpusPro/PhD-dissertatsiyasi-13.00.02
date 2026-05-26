#!/usr/bin/env python3
"""
PhD dissertatsiyasi tahriri uchun yordamchi skript.
- document.xml dan paragraflarni ajratib oladi
- berilgan replacements.json asosida matnlarni almashtiradi (paragraph-level)
- formatlash xususiyatlarini (pPr) saqlaydi, runlarni birlashtirib pastki run rPr siga koʻchiradi
- yangi .docx faylini yaratadi
"""
import os, sys, re, json, zipfile, shutil
import xml.etree.ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
ET.register_namespace('w', W)
WNS = '{' + W + '}'

ORIG_DOCX = '/projects/sandbox/PhD-dissertatsiyasi-13.00.02/21.05.2026_PhD.docx'
WORK_DIR = '/projects/sandbox/PhD-dissertatsiyasi-13.00.02/_extract'
OUT_DOCX = '/projects/sandbox/PhD-dissertatsiyasi-13.00.02/21.05.2026_PhD.docx'


def get_paragraph_text(p):
    """Paragraph elementidan toza matn chiqarib oladi."""
    parts = []
    for child in p.iter():
        tag = child.tag
        if tag == WNS + 't' and child.text:
            parts.append(child.text)
        elif tag == WNS + 'tab':
            parts.append('\t')
        elif tag == WNS + 'br':
            parts.append('\n')
    return ''.join(parts)


def replace_paragraph_text(p, new_text):
    """
    Paragraphdagi barcha runlarni o'chiradi va yangi matn bilan bitta run sifatida qoʻyadi.
    Birinchi run rPr (character properties) saqlab qolinadi (agar mavjud bo'lsa).
    pPr (paragraph properties) saqlab qolinadi.
    """
    # Birinchi run rPr ni topish
    first_rpr = None
    for r in p.findall(WNS + 'r'):
        rpr = r.find(WNS + 'rPr')
        if rpr is not None:
            first_rpr = rpr
            break

    # Avval pPr ni saqlab qolish
    ppr = p.find(WNS + 'pPr')

    # Hammasini olib tashlash
    children_to_remove = list(p)
    for c in children_to_remove:
        p.remove(c)

    # pPr ni qaytarib qoʻyish
    if ppr is not None:
        p.append(ppr)

    # Yangi run yaratish (\n bilan ajratilgan boʻlsa, ularni br ga aylantirish)
    lines = new_text.split('\n')
    for idx, line in enumerate(lines):
        r = ET.SubElement(p, WNS + 'r')
        if first_rpr is not None:
            # Copy rPr
            import copy
            r.append(copy.deepcopy(first_rpr))
        if line:
            t = ET.SubElement(r, WNS + 't')
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t.text = line
        if idx < len(lines) - 1:
            ET.SubElement(r, WNS + 'br')


def load_document():
    tree = ET.parse(os.path.join(WORK_DIR, 'word', 'document.xml'))
    return tree


def save_document(tree):
    """Modified document.xml ni saqlaydi va yangi docx faylini yigʻadi."""
    doc_xml_path = os.path.join(WORK_DIR, 'word', 'document.xml')
    # XML deklaratsiya bilan yozish (standalone="yes")
    xml_str = ET.tostring(tree.getroot(), encoding='UTF-8', xml_declaration=False)
    with open(doc_xml_path, 'wb') as f:
        f.write(b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n')
        f.write(xml_str)

    # docx ni qayta zip qilish
    out_path = OUT_DOCX
    if os.path.exists(out_path):
        os.remove(out_path)

    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(WORK_DIR):
            # full_text.txt ni docx ga qoʻshmaymiz
            for f in files:
                if f == 'full_text.txt':
                    continue
                full = os.path.join(root, f)
                rel = os.path.relpath(full, WORK_DIR)
                zf.write(full, rel)
    print(f"Saqlandi: {out_path}")


def apply_replacements(tree, replacements):
    """
    replacements: list of dicts with 'find' (substring of paragraph text) and 'replace' (new text)
    Yoki: list of (old_text, new_text) tuples.

    Birinchi mos kelgan paragraf almashtiriladi. Agar ko'p marta uchrasa, hammasi.
    """
    root = tree.getroot()
    body = root.find(WNS + 'body')
    paragraphs = list(body.iter(WNS + 'p'))

    applied = 0
    not_found = []

    for item in replacements:
        if isinstance(item, dict):
            find_text = item['find']
            replace_text = item['replace']
            mode = item.get('mode', 'exact')  # 'exact' or 'startswith' or 'contains'
        else:
            find_text, replace_text = item
            mode = 'exact'

        found = False
        for p in paragraphs:
            txt = get_paragraph_text(p).strip()
            match = False
            if mode == 'exact' and txt == find_text.strip():
                match = True
            elif mode == 'startswith' and txt.startswith(find_text.strip()[:80]):
                match = True
            elif mode == 'contains' and find_text.strip() in txt:
                match = True

            if match:
                replace_paragraph_text(p, replace_text)
                applied += 1
                found = True
                break  # faqat birinchi mosni almashtiramiz

        if not found:
            not_found.append(find_text[:80])

    print(f"Tahrir qoʻllandi: {applied}/{len(replacements)}")
    if not_found:
        print("Topilmagan paragraflar:")
        for nf in not_found:
            print(f"  - {nf!r}")
    return applied, not_found


if __name__ == '__main__':
    cmd = sys.argv[1] if len(sys.argv) > 1 else 'help'

    if cmd == 'list':
        # Paragraflarni raqamlangan holda chiqaradi
        tree = load_document()
        body = tree.getroot().find(WNS + 'body')
        for i, p in enumerate(body.iter(WNS + 'p')):
            txt = get_paragraph_text(p).strip()
            if txt:
                print(f"[{i}] {txt[:120]}")

    elif cmd == 'apply':
        # JSON faylidan replacements ni o'qib qo'llaydi
        json_path = sys.argv[2]
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        tree = load_document()
        apply_replacements(tree, data)
        save_document(tree)

    elif cmd == 'help':
        print("Foydalanish: edit_docx.py [list|apply <json_file>]")
