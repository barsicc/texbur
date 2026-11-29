"""Собрать печатный доклад и контактный лист по готовой презентации."""

import argparse
from pathlib import Path
import re

import fitz
from PIL import Image, ImageDraw
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from pptx import Presentation

STEM = 'Математические_модели_процесса_бурения'


def normalize(value):
    return ' '.join(value.split())


def speech_text(path, presentation):
    raw = path.read_text(encoding='utf-8').strip()
    sections = re.split(r'^## (\d+)\. (.+)$', raw, flags=re.MULTILINE)
    title = sections[0].strip().removeprefix('# ')
    entries = [(int(n), name, body.strip()) for n, name, body in zip(sections[1::3], sections[2::3], sections[3::3])]
    count = len(presentation.slides)
    if [n for n, _, _ in entries] != list(range(1, count+1)):
        raise ValueError('Порядок разделов доклада должен совпадать со слайдами')
    for (number, name, _), slide in zip(entries, presentation.slides):
        slide_text = {normalize(shape.text) for shape in slide.shapes if shape.has_text_frame}
        if name not in slide_text:
            raise ValueError(f'Заголовок слайда {number} не совпадает с докладом: {name}')
    return title, entries


def member_style(styles, name, size, font_name='Arial', bold=False, color=None):
    style = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.font.name = font_name
    style.font.size = Pt(size)
    style.font.bold = bold
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    return style


def make_speech(title, entries, path):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.0)
    section.top_margin, section.bottom_margin, section.footer_distance = Cm(1.88), Cm(1.84), Cm(.89)
    properties = doc.core_properties
    for field in ('author', 'last_modified_by', 'comments', 'keywords', 'subject', 'category'):
        setattr(properties, field, '')
    properties.title = title + '. Текст доклада'
    body = doc.styles['Normal']
    body.font.name = 'Arial'
    body.font.size = Pt(13)
    body.paragraph_format.line_spacing = 1.18
    body.paragraph_format.space_after = Pt(6)
    body.paragraph_format.keep_together = True
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'ru-RU')
    body.element.get_or_add_rPr().append(lang)

    head = member_style(doc.styles, 'Заголовок слайда', 13.5, bold=True, color='005E67')
    head.paragraph_format.space_before = Pt(7)
    head.paragraph_format.space_after = Pt(4)
    head.paragraph_format.keep_with_next = True
    head.paragraph_format.keep_together = True
    cover = member_style(doc.styles, 'Название доклада', 19, bold=True, color='192A31')
    cover.paragraph_format.space_after = Pt(9)
    cover.paragraph_format.keep_with_next = True
    coverage = member_style(doc.styles, 'Вид документа', 10.5, bold=True, color='42545C')
    coverage.paragraph_format.space_after = Pt(3)
    coverage.paragraph_format.keep_with_next = True

    doc.add_paragraph('Текст устного доклада', 'Вид документа')
    doc.add_paragraph(title, 'Название доклада')
    for number, name, content in entries:
        heading = doc.add_paragraph(f'{number:02d}  {name}', 'Заголовок слайда')
        if number in (6, 10, 14):
            heading.paragraph_format.page_break_before = True
        for paragraph in content.split('\n\n'):
            doc.add_paragraph(normalize(paragraph))

    foot = section.footer.paragraphs[0]
    foot.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = foot.add_run('Стр. ')
    run.font.name = 'Arial'
    run.font.size = Pt(10)
    number_field = OxmlElement('w:fldSimple')
    number_field.set(qn('w:instr'), 'PAGE')
    foot._p.append(number_field)
    doc.save(path)


def make_contact_sheet(pdf, path):
    columns = 4
    x_step, y_step = 452, 360
    pad, top = 26, 26
    slide_width, slide_height = 428, 321
    with fitz.open(pdf) as source:
        rows = (len(source)+columns-1)//columns
        sheet = Image.new('RGB', (2*pad+x_step*(columns-1)+slide_width, top+y_step*rows+4), '#F1F2F0')
        draw = ImageDraw.Draw(sheet)
        for i, page in enumerate(source):
            x = pad+i%columns*x_step
            y = top+i//columns*y_step
            raster = page.get_pixmap(matrix=fitz.Matrix(slide_width/page.rect.width, slide_height/page.rect.height), alpha=False)
            sheet.paste(Image.frombytes('RGB', (raster.width, raster.height), raster.samples), (x,y))
            draw.text((x,y+slide_height+5), f'{i+1:02d}', fill='#005E67', font_size=21)
    sheet.save(path, optimize=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path, help='Локальный каталог с готовыми PPTX и PDF')
    folder = parser.parse_args().output
    title, entries = speech_text(Path(__file__).with_name('ТЕКСТ_ДОКЛАДА.md'), Presentation(folder/f'{STEM}.pptx'))
    make_speech(title, entries, folder/'Текст_доклада.docx')
    make_contact_sheet(folder/f'{STEM}.pdf', folder/'Контактный_лист.png')
    print('Слов в произносимом тексте:', sum(len(re.findall(r'[\w]+(?:[-.,][\w]+)*', body)) for _,_,body in entries))


if __name__=='__main__':
    main()
