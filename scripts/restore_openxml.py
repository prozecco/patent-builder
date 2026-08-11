#!/usr/bin/env python3
"""OpenXML Restoration Engine v13.1
Requires: pip install python-docx lxml
Usage: python restore_openxml.py source.docx ledger.txt output.docx
"""
import sys, zipfile, shutil, os
from lxml import etree
WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def load_ledger(path):
    mapping = {}
    with open(path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('===') or line.startswith('---'): continue
            parts = line.split('\t')
            if len(parts) >= 3 and parts[0].startswith('SEG-'):
                mapping[parts[1].strip()] = parts[2].strip()
    return mapping
def restore(source, ledger_path, output):
    shutil.copy2(source, output)
    mapping = load_ledger(ledger_path)
    with zipfile.ZipFile(output, 'r') as z:
        doc_xml = z.read('word/document.xml')
    tree = etree.fromstring(doc_xml)
    nodes = tree.findall('.//{' + WORD_NS + '}t')
    count = 0
    for n in nodes:
        if n.text and n.text.strip() in mapping:
            n.text = mapping[n.text.strip()]
            count += 1
    modified = etree.tostring(tree, xml_declaration=True, encoding='UTF-8', standalone=True)
    tmp = output + '.tmp'
    with zipfile.ZipFile(output, 'r') as zi:
        with zipfile.ZipFile(tmp, 'w') as zo:
            for item in zi.infolist():
                zo.writestr(item, modified if item.filename == 'word/document.xml' else zi.read(item.filename))
    os.replace(tmp, output)
    print(f'Done: {count} nodes replaced -> {output}')
if __name__ == '__main__':
    if len(sys.argv) != 4:
        print('Usage: python restore_openxml.py <source.docx> <ledger.txt> <output.docx>')
        sys.exit(1)
    restore(sys.argv[1], sys.argv[2], sys.argv[3])