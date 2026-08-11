#!/usr/bin/env python3
"""
Universal DIP Patent Offline Processor v17.0
Description: Converts TSV mapping ledger into a strict DIP-formatted Word document (.docx).
Usage:
    python dip_patent_offline_processor.py <ledger.txt> <output.docx>
"""

import os
import re
import sys
import docx
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt


def set_run_font(
    run, font_name='Angsana New', size_pt=16, bold=False, underline=False
):
  run.font.name = font_name
  rPr = run._element.get_or_add_rPr()
  rFonts = OxmlElement('w:rFonts')
  for font_type in ('w:ascii', 'w:hAnsi', 'w:cs'):
    rFonts.set(qn(font_type), font_name)
  rPr.append(rFonts)
  run.font.size = Pt(size_pt)
  run.bold = bold
  run.underline = underline


def set_paragraph_thai_distribute(p):
  p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
  pPr = p._element.get_or_add_pPr()
  jc = OxmlElement('w:jc')
  jc.set(qn('w:val'), 'thaiDistribute')
  pPr.append(jc)


def add_dip_heading(doc, text, level=1):
  p = doc.add_paragraph()
  p.paragraph_format.space_before = Pt(12)
  p.paragraph_format.space_after = Pt(6)
  p.paragraph_format.line_spacing = 1.15
  if level == 1:
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, 'Angsana New', 18, bold=True, underline=True)
  elif level == 2:
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_run_font(run, 'Angsana New', 16, bold=True, underline=True)
  return p


def add_dip_body_paragraph(
    doc, text, indent_inches=0.5, thai_distribute=True, p_tag=''
):
  p = doc.add_paragraph()
  if thai_distribute:
    set_paragraph_thai_distribute(p)
  else:
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

  p.paragraph_format.first_line_indent = Inches(indent_inches)
  p.paragraph_format.space_before = Pt(0)
  p.paragraph_format.space_after = Pt(4)
  p.paragraph_format.line_spacing = 1.15

  full_text = f'{p_tag} {text}'.strip() if p_tag else text
  run = p.add_run(full_text)
  set_run_font(run, 'Angsana New', 16, bold=False)
  return p


def parse_ledger_smart_sections(ledger_file):
  segments = []
  with open(ledger_file, 'r', encoding='utf-8') as f:
    for line in f:
      line = line.strip()
      if not line or line.startswith('===') or line.startswith('---'):
        continue
      parts = line.split('\t')
      if len(parts) >= 3 and parts[0].startswith('SEG-'):
        segments.append({
            'id': parts[0].strip(),
            'en': parts[1].strip(),
            'th': parts[2].strip(),
        })

  headers = {
      'SPECIFICATION': [
          'specification',
          'description',
          'รายละเอียดการประดิษฐ์',
      ],
      'CROSS_REF': [
          'cross-reference to related applications',
          'การอ้างอิงโยงถึงคำขอรับสิทธิบัตรที่เกี่ยวข้อง',
      ],
      'TECH_FIELD': [
          'technical field',
          'field',
          'สาขาวิทยาการที่เกี่ยวข้องกับการประดิษฐ์',
      ],
      'BACKGROUND': [
          'background art',
          'background',
          'background of the invention',
          'ภูมิหลังของศิลปะหรือวิทยาการที่เกี่ยวข้อง',
          'ภูมิหลังของศิลปะ',
      ],
      'SUMMARY': [
          'summary of invention',
          'summary of the invention',
          'summary',
          'ลักษณะและความมุ่งหมายของการประดิษฐ์',
      ],
      'DRAWINGS': [
          'brief description of drawings',
          'brief description of the drawings',
          'brief description',
          'คำอธิบายรูปเขียนโดยย่อ',
      ],
      'DETAILED': [
          'description of embodiments',
          'detailed description of the invention',
          'detailed description',
          'การเปิดเผยการประดิษฐ์โดยสมบูรณ์',
      ],
      'BEST_MODE': [
          'best mode',
          'best mode for carrying out the invention',
          'วิธีการในการประดิษฐ์ที่ดีที่สุด',
      ],
      'REF_SIGNS': [
          'reference signs list',
          'reference numerals',
          'รายการเครื่องหมายอ้างอิง',
          'คำอธิบายเลขอ้างอิง',
      ],
      'CLAIMS': [
          'claims',
          'claim',
          'ข้อถือสิทธิ',
          'what is claimed is:',
          'claims:',
      ],
      'ABSTRACT': ['abstract', 'บทสรุปการประดิษฐ์'],
  }

  def match_header(en_t, th_t):
    en_c, th_c = en_t.strip().lower(), th_t.strip().lower()
    if len(en_c.split()) <= 6:
      for sec_name, keywords in headers.items():
        for kw in keywords:
          if en_c == kw or th_c == kw:
            return sec_name
    return None

  sections = {
      'TITLE': '',
      'CROSS_REF': [],
      'TECH_FIELD': [],
      'BACKGROUND': [],
      'SUMMARY': [],
      'DRAWINGS': [],
      'DETAILED': [],
      'BEST_MODE': [],
      'REF_SIGNS': [],
      'CLAIMS': [],
      'ABSTRACT': [],
  }

  current_sec = None

  for seg in segments:
    en_t, th_t = seg['en'].strip(), seg['th'].strip()
    sec_found = match_header(en_t, th_t)

    if sec_found == 'SPECIFICATION':
      current_sec = 'AFTER_SPEC'
      continue

    if current_sec == 'AFTER_SPEC':
      if not sec_found:
        sections['TITLE'] = th_t
        current_sec = None
        continue
      else:
        current_sec = sec_found

    if sec_found:
      current_sec = sec_found
      continue

    if current_sec and current_sec in sections:
      sections[current_sec].append(seg)

  return sections


def group_segments_into_paragraphs(seg_list):
  """Groups segments into single paragraphs based on [0001] inline markers."""
  grouped_paragraphs = []
  p_tag_re = re.compile(r'^\s*(\[\d{4}\])\s*(.*)')

  current_p_tag = ''
  current_p_text = ''

  for seg in seg_list:
    th_text = seg['th'].strip()
    m = p_tag_re.match(th_text)

    if m:
      if current_p_text or current_p_tag:
        grouped_paragraphs.append((current_p_tag, current_p_text.strip()))
      current_p_tag = m.group(1)
      current_p_text = m.group(2)
    else:
      if (
          th_text.startswith('<')
          or th_text.startswith('(')
          or (
              th_text.startswith('[')
              and not th_text.startswith('[0')
              and not th_text.startswith('[1')
          )
      ):
        if current_p_text or current_p_tag:
          grouped_paragraphs.append((current_p_tag, current_p_text.strip()))
          current_p_tag = ''
          current_p_text = ''
        grouped_paragraphs.append(('', th_text))
      else:
        if current_p_text:
          current_p_text += ' ' + th_text
        else:
          current_p_text = th_text

  if current_p_text or current_p_tag:
    grouped_paragraphs.append((current_p_tag, current_p_text.strip()))

  return grouped_paragraphs


def process_offline_dip_patent(ledger_file, output_path):
  doc = Document()
  for sec in doc.sections:
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = (
        Inches(1.0)
    )

  sections = parse_ledger_smart_sections(ledger_file)

  # -------------------------------------------------------------
  # SECTION 1 - รายละเอียดการประดิษฐ์
  # -------------------------------------------------------------
  add_dip_heading(doc, 'รายละเอียดการประดิษฐ์', level=1)

  # Title
  p_title = doc.add_paragraph()
  p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p_title.paragraph_format.space_before, p_title.paragraph_format.space_after = (
      Pt(6),
      Pt(12),
  )
  r_title_lbl = p_title.add_run('ชื่อที่แสดงถึงการประดิษฐ์: ')
  set_run_font(r_title_lbl, 'Angsana New', 16, bold=True, underline=True)
  r_title_val = p_title.add_run(sections.get('TITLE', '').strip())
  set_run_font(r_title_val, 'Angsana New', 16, bold=True, underline=True)

  # Heading 1: สาขาวิทยาการที่เกี่ยวข้องกับการประดิษฐ์
  add_dip_heading(doc, 'สาขาวิทยาการที่เกี่ยวข้องกับการประดิษฐ์', level=2)
  tf_groups = group_segments_into_paragraphs(sections['TECH_FIELD'])
  if tf_groups:
    for tag, txt in tf_groups:
      add_dip_body_paragraph(doc, txt, p_tag=tag)
  else:
    add_dip_body_paragraph(doc, '(ไม่ได้ระบุ)', thai_distribute=False)

  # Heading 2: ภูมิหลังของศิลปะหรือวิทยาการที่เกี่ยวข้อง
  add_dip_heading(doc, 'ภูมิหลังของศิลปะหรือวิทยาการที่เกี่ยวข้อง', level=2)
  bg_groups = group_segments_into_paragraphs(sections['BACKGROUND'])
  if bg_groups:
    for tag, txt in bg_groups:
      add_dip_body_paragraph(doc, txt, p_tag=tag)
  else:
    add_dip_body_paragraph(doc, '(ไม่ได้ระบุ)', thai_distribute=False)

  # Heading 3: ลักษณะและความมุ่งหมายของการประดิษฐ์
  add_dip_heading(doc, 'ลักษณะและความมุ่งหมายของการประดิษฐ์', level=2)
  sum_groups = group_segments_into_paragraphs(sections['SUMMARY'])
  if sum_groups:
    for tag, txt in sum_groups:
      add_dip_body_paragraph(doc, txt, p_tag=tag)
  else:
    add_dip_body_paragraph(doc, '(ไม่ได้ระบุ)', thai_distribute=False)

  # Heading 4: การเปิดเผยการประดิษฐ์โดยสมบูรณ์
  add_dip_heading(doc, 'การเปิดเผยการประดิษฐ์โดยสมบูรณ์', level=2)
  detailed_groups = group_segments_into_paragraphs(sections['DETAILED'])
  if detailed_groups:
    for tag, txt in detailed_groups:
      add_dip_body_paragraph(doc, txt, p_tag=tag)
  else:
    add_dip_body_paragraph(doc, '(ไม่ได้ระบุ)', thai_distribute=False)

  # Placement 1: Reference Signs List FIRST
  if sections['REF_SIGNS']:
    ref_groups = group_segments_into_paragraphs(sections['REF_SIGNS'])
    for tag, txt in ref_groups:
      add_dip_body_paragraph(
          doc, txt, p_tag=tag, indent_inches=0.5, thai_distribute=False
      )

  # Placement 2: Cross-Reference SECOND
  if sections['CROSS_REF']:
    p_cross_hdr = doc.add_paragraph()
    p_cross_hdr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cross_hdr.paragraph_format.first_line_indent = Inches(0.5)
    r_cross = p_cross_hdr.add_run(
        'การอ้างอิงโยงถึงคำขอรับสิทธิบัตรที่เกี่ยวข้อง'
    )
    set_run_font(r_cross, 'Angsana New', 16, bold=True)

    cross_groups = group_segments_into_paragraphs(sections['CROSS_REF'])
    for tag, txt in cross_groups:
      add_dip_body_paragraph(
          doc, txt, p_tag=tag, indent_inches=0.5, thai_distribute=True
      )

  # Heading 5: คำอธิบายรูปเขียนโดยย่อ
  add_dip_heading(doc, 'คำอธิบายรูปเขียนโดยย่อ', level=2)
  if sections['DRAWINGS']:
    draw_groups = group_segments_into_paragraphs(sections['DRAWINGS'])
    for tag, txt in draw_groups:
      add_dip_body_paragraph(
          doc, txt, p_tag=tag, indent_inches=0.5, thai_distribute=False
      )
  else:
    add_dip_body_paragraph(doc, '---------', indent_inches=0.5, thai_distribute=False)

  # Heading 6: วิธีการในการประดิษฐ์ที่ดีที่สุด
  add_dip_heading(doc, 'วิธีการในการประดิษฐ์ที่ดีที่สุด', level=2)
  if sections['BEST_MODE']:
    bm_groups = group_segments_into_paragraphs(sections['BEST_MODE'])
    for tag, txt in bm_groups:
      add_dip_body_paragraph(doc, txt, p_tag=tag)
  else:
    add_dip_body_paragraph(
        doc,
        'ดังที่ได้กล่าวไว้แล้วในหัวข้อการเปิดเผยการประดิษฐ์โดยสมบูรณ์',
        indent_inches=0.5,
        thai_distribute=False,
    )

  # -------------------------------------------------------------
  # SECTION 2 - ข้อถือสิทธิ (Claims with Indent 0.5" & Hierarchy)
  # -------------------------------------------------------------
  doc.add_page_break()
  add_dip_heading(doc, 'ข้อถือสิทธิ', level=1)

  if sections['CLAIMS']:
    for seg in sections['CLAIMS']:
      th_text = seg['th'].strip()
      en_text = seg['en'].strip()

      m_main = re.match(r'^\s*(\d+)\.\s*(.*)', th_text) or re.match(
          r'^\s*(\d+)\.\s*(.*)', en_text
      )

      p_claim = doc.add_paragraph()
      set_paragraph_thai_distribute(p_claim)
      p_claim.paragraph_format.space_before = Pt(0)
      p_claim.paragraph_format.space_after = Pt(4)
      p_claim.paragraph_format.line_spacing = 1.15

      if m_main:
        p_claim.paragraph_format.first_line_indent = Inches(0.5)
      else:
        p_claim.paragraph_format.first_line_indent = Inches(0.75)

      r_c = p_claim.add_run(th_text)
      set_run_font(r_c, 'Angsana New', 16, bold=False)
  else:
    add_dip_body_paragraph(
        doc, '(ไม่มี)', indent_inches=0.0, thai_distribute=False
    )

  # -------------------------------------------------------------
  # SECTION 3 - บทสรุปการประดิษฐ์
  # -------------------------------------------------------------
  doc.add_page_break()
  add_dip_heading(doc, 'บทสรุปการประดิษฐ์', level=1)
  abs_groups = group_segments_into_paragraphs(sections['ABSTRACT'])
  if abs_groups:
    for tag, txt in abs_groups:
      add_dip_body_paragraph(
          doc, txt, p_tag=tag, indent_inches=0.5, thai_distribute=True
      )
  else:
    add_dip_body_paragraph(
        doc, '(ไม่ได้ระบุ)', indent_inches=0.5, thai_distribute=False
    )

  # -------------------------------------------------------------
  # SECTION 4 - รูปเขียน
  # -------------------------------------------------------------
  doc.add_page_break()
  add_dip_heading(doc, 'รูปเขียน', level=1)
  fig_cnt = len(sections['DRAWINGS'])
  if fig_cnt > 0:
    for i in range(1, fig_cnt + 1):
      add_dip_body_paragraph(
          doc, f'รูปที่ {i}', indent_inches=0.0, thai_distribute=False
      )
  else:
    add_dip_body_paragraph(
        doc, '(ไม่มี)', indent_inches=0.0, thai_distribute=False
    )

  # -------------------------------------------------------------
  # SECTION 5 - ตารางแสดงลำดับ
  # -------------------------------------------------------------
  doc.add_page_break()
  add_dip_heading(doc, 'ตารางแสดงลำดับ', level=1)
  add_dip_body_paragraph(doc, '(ไม่มี)', indent_inches=0.0, thai_distribute=False)

  doc.save(output_path)
  print(f'[SUCCESS] Offline DIP DOCX Generated: {output_path}')


if __name__ == '__main__':
  if len(sys.argv) < 3:
    print(
        'Usage: python dip_patent_offline_processor.py <ledger.txt>'
        ' <output.docx>'
    )
    sys.exit(1)

  process_offline_dip_patent(sys.argv[1], sys.argv[2])