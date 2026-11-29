"""Локальная сборка трёх проб 6А из оригинального шаблона преподавателя."""

import argparse
import math
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from urllib.request import Request, urlopen
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

ink = '192A31'
teal = '005E67'
red = '963E2E'
muted = '42545C'
line_gray = 'CDD3D5'
paper = 'FAFAF8'
gray = 'E6E7E6'
white = 'FFFFFF'
font = 'Arial'

def color(value):
    return RGBColor.from_string(value)

def shape(slide, kind, x, y, w, h, fill, stroke=None, weight=1):
    s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = color(fill)
    if stroke:
        s.line.color.rgb = color(stroke)
        s.line.width = Pt(weight)
    else:
        s.line.fill.background()
    return s

def rect(slide, x, y, w, h, fill, stroke=None):
    return shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h, fill, stroke)

def text(slide, value, x, y, w, h, size=17, tint=ink, bold=False,
         align=PP_ALIGN.LEFT, href=None, leading=1.04):
    s = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = s.text_frame
    tf.clear()
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, row in enumerate(value.split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = p.space_after = Pt(0)
        p.line_spacing = leading
        run = p.add_run()
        run.text = row
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color(tint)
        run.font.underline = False
    if href:
        s.click_action.hyperlink.address = href
    return s

def line(slide, x1, y1, x2, y2, tint, weight=1.2, arrow=False, dashed=False):
    s = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Inches, (x1,y1,x2,y2)))
    s.line.color.rgb = color(tint)
    s.line.width = Pt(weight)
    if dashed:
        e = OxmlElement('a:prstDash')
        e.set('val', 'dash')
        s.line._get_or_add_ln().append(e)
    if arrow:
        tip = OxmlElement('a:tailEnd')
        tip.set('type','triangle')
        s.line._get_or_add_ln().append(tip)
    return s

def polygon(slide, points, fill, stroke, weight=1):
    b = slide.shapes.build_freeform(*map(Inches, points[0]))
    b.add_line_segments([tuple(map(Inches, p)) for p in points[1:]], close=True)
    s = b.convert_to_shape()
    s.fill.solid()
    s.fill.fore_color.rgb = color(fill)
    s.line.color.rgb = color(stroke)
    s.line.width = Pt(weight)
    return s

def shell(slide, title, subtitle=None):
    for ph in list(slide.placeholders):
        # The master and layout are retained. Blank slide-level placeholders are redundant.
        ph._element.getparent().remove(ph._element)
    rect(slide, 1.79, .42, 7.99, 1.34, gray)
    rect(slide, 1.79, .42, .078, 1.34, teal)
    if subtitle:
        text(slide, title, 2.04, .52, 7.50, .54, 30, bold=True)
        text(slide, subtitle, 2.05, 1.15, 7.45, .31, 16, muted)
    else:
        text(slide, title, 2.04, .55, 7.53, 1.05, 28, bold=True, leading=1.01)
    rect(slide, .23, 2.03, 9.54, 5.24, paper)

def source(slide, label, href=None):
    text(slide,label,.50,6.94,9.0,.21,11.5,muted,href=href)

jiao = 'https://pmc.ncbi.nlm.nih.gov/articles/PMC10933403/'
tri_page = 'https://commons.wikimedia.org/wiki/File:Rollenmeissel_17.5inch.jpg'
pdc_page = 'https://commons.wikimedia.org/wiki/File:Polycrystalline_diamond_compact_head.jpg'

photos = {
    'tricone.jpg': 'https://upload.wikimedia.org/wikipedia/commons/9/9f/Rollenmeissel_17.5inch.jpg',
    'pdc.jpg': 'https://upload.wikimedia.org/wikipedia/commons/5/5a/Polycrystalline_diamond_compact_head.jpg',
}


def make_slides(prs, photo_dir):
    if len(prs.slides) != 1 or (prs.slide_width, prs.slide_height) != (Inches(10), Inches(7.5)):
        raise ValueError('Ожидается исходный шаблон из одного слайда размером 10 × 7,5 дюйма')
    layout = prs.slides[0].slide_layout
    ill = prs.slides[0]
    shell(ill, 'Как долота разрушают породу', 'Два механизма контакта с забоем')
    for x, name, file, credit, license_name, url, explanation in [
        (.50, 'Шарошечное', 'tricone.jpg', 'Techcollector', 'CC BY-SA 3.0', tri_page,
         'Зубья вдавливаются в породу.\nВнедрение определяет размер скола.'),
        (5.10, 'PDC с неподвижными резцами', 'pdc.jpg', 'Epolk', 'CC BY-SA 4.0', pdc_page,
         'Резцы срезают слой породы.\nМомент включает резание и трение.')]:
        text(ill, name, x, 2.17, 4.40, .40, 20, teal, True)
        frame_y, frame_w, frame_h = 2.69, 4.40, 2.48
        rect(ill, x, frame_y, frame_w, frame_h, 'F0F0EF', line_gray)
        image_path = photo_dir / file
        with Image.open(image_path) as photo:
            iw, ih = photo.size
        scale = min(frame_w / iw, frame_h / ih)
        w,h = iw*scale, ih*scale
        ill.shapes.add_picture(str(image_path), Inches(x+(frame_w-w)/2), Inches(frame_y+(frame_h-h)/2), Inches(w), Inches(h))
        text(ill, f'{credit} / {license_name}',x+.02,5.25,4.36,.24,11.5,muted,href=url)
        rect(ill,x,5.66,4.40,1.10,gray)
        text(ill,explanation,x+.12,5.76,4.16,.89,15.3,ink,leading=1.17)
    source(ill, 'Механизмы разрушения [3, 4, 7]')

    mat = prs.slides.add_slide(layout)
    shell(mat, 'Удельная механическая энергия', 'Механическая работа на единицу пройденного объёма')
    rect(mat,.50,2.28,4.39,1.23,'F0F1F0',line_gray)
    text(mat,'Eₘ =',.72,2.66,.82,.33,27,bold=True)
    for x,w,top,bottom,tint in [(1.58,.70,'F','A',teal),(2.81,1.28,'Mω','Av',red)]:
        text(mat,top,x,2.43,w,.32,23,tint,True,PP_ALIGN.CENTER)
        line(mat,x,2.86,x+w,2.86,tint,1.35)
        text(mat,bottom,x,2.94,w,.33,23,tint,True,PP_ALIGN.CENTER)
    text(mat,'+',2.44,2.66,.27,.34,23,align=PP_ALIGN.CENTER)
    text(mat,'Дж/м³ = Па',.56,3.64,4.25,.28,15.5,muted)
    text(mat,'F  нагрузка на долото, Н\nA  площадь забоя, м²\nM  момент на долоте, Н·м\nω  угловая скорость, рад/с\nv   механическая скорость, м/с',.56,4.12,4.18,1.46,15.5,leading=1.19)
    # A side view of the bit and its swept rock volume.
    rock = 'DDD6C9'
    rect(mat,5.08,4.77,4.40,.77,rock)
    rect(mat,6.23,4.77,1.77,.33,'C7DDDF',teal)
    for row in range(3):
        y = 4.91 + row * .22
        for col in range(3):
            x = 5.18 + col * .34
            line(mat, x, y, x + .10, y - .035, '9C8D7D', .63)
    rect(mat,6.88,3.02,.45,.74,'87979D',ink)
    polygon(mat,[(6.88,3.68),(7.33,3.68),(7.77,4.33),(7.77,4.49),(6.45,4.49),(6.45,4.33)],'AFBDC1',ink)
    for x in (6.51,6.82,7.14,7.46):
        polygon(mat,[(x,4.46),(x+.22,4.46),(x+.22,4.66),(x+.12,4.77),(x,4.68)],'82939A',ink)
    line(mat,6.23,4.77,6.23,4.40,teal,.75,dashed=True)
    line(mat,8.00,4.77,8.00,4.40,teal,.75,dashed=True)
    line(mat,5.70,3.60,5.70,4.53,teal,2.1,arrow=True)
    text(mat,'F, v',5.16,3.96,.48,.34,18,teal,True)
    arc=[(7.11+.78*math.cos(math.radians(a)),3.51+.30*math.sin(math.radians(a))) for a in range(174,-22,-14)]
    for idx,(p,q) in enumerate(zip(arc,arc[1:])):
        line(mat,*p,*q,red,1.65,arrow=idx==len(arc)-2)
    text(mat,'M, ω',7.98,3.39,1.18,.36,18,red,True)
    text(mat,'Осевая мощность  Fv',5.13,2.32,4.13,.31,17,teal,True)
    text(mat,'Вращательная мощность  Mω',5.13,2.71,4.14,.29,17,red,True)
    line(mat,7.97,4.77,8.17,4.62,teal,.9)
    text(mat,'A, м²',8.22,4.45,1.10,.25,14,teal,True)
    line(mat,8.01,5.00,8.18,5.00,teal,.90)
    text(mat,'Объёмный темп\nAv, м³/с',8.23,4.90,1.22,.43,11.3,teal,True)
    rect(mat,.50,5.83,8.98,.90,gray)
    text(mat,'При тех же нагрузке и оборотах рост момента без роста скорости повышает Eₘ.\nПричину уточняют по породе, износу и очистке. Формула при v > 0.',.66,5.96,8.64,.62,15.0,leading=1.15)
    source(mat, 'Teale [12]. Пример энергетической диагностики по свите Асмари [13].')

    chart = prs.slides.add_slide(layout)
    shell(chart, 'Точность прогноза углубления', 'Jiao и соавт. [8] · Случайное разбиение записей 80/20')
    rect(chart,.50,2.27,8.98,.51,gray)
    text(chart,'Халахатанг · сглаженная скорость · одна проверочная выборка для трёх моделей',.65,2.33,8.65,.36,15.4)
    start_x, chart_w = 3.12,5.43
    for t in range(0,11,2):
        x = start_x + t*chart_w/10
        line(chart,x,2.97,x,5.26,'D5DADB' if t else muted,.9 if t else 1.15)
        text(chart,str(t),x-.19,5.32,.38,.26,13.5,muted,align=PP_ALIGN.CENTER)
    line(chart,start_x,5.26,start_x+chart_w,5.26,muted,1.05)
    for y, name, val, tint in [
        (3.24,'Степенная база',9.0874,'586A72'),
        (3.97,'Случайный лес',1.6072,teal),
        (4.70,'База + поправка',1.5861,red)]:
        text(chart,name,.57,y-.17,2.46,.35,17,ink,True)
        w=val*chart_w/10
        rect(chart,start_x,y-.17,w,.34,tint)
        text(chart,f'{val:.4f}'.replace('.',','),start_x+w+.12,y-.17,1.02,.35,17,ink,True)
    text(chart,'Среднеквадратическая ошибка RMSE, м/ч',3.12,5.65,6.3,.30,15,muted)
    rect(chart,.50,6.08,8.98,.66,gray)
    text(chart,'Лес и гибрид близки по RMSE. Относительная ошибка ниже у леса.',.66,6.21,8.65,.34,16.5,ink,True)
    source(chart, 'Jiao и соавт. (2024) [8, табл. 7]. График по опубликованным значениям.', jiao)

    prs.core_properties.author = ''
    prs.core_properties.last_modified_by = ''
    prs.core_properties.title = 'Математические модели процесса бурения. Пробы 6А'
    prs.core_properties.subject = 'Материалы для совместной визуальной приёмки'
    return prs


def convert(soffice, profile, source, destination, extension):
    subprocess.run([
        soffice, f'-env:UserInstallation={profile.as_uri()}',
        '--headless', '--convert-to', extension, '--outdir', str(destination), str(source),
    ], check=True)
    return destination / source.with_suffix(f'.{extension}').name


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('template', type=Path, help='Оригинальный .ppt преподавателя')
    parser.add_argument('output', type=Path, help='Каталог вне Git для PPTX и PDF')
    parser.add_argument('--photos', type=Path, help='Каталог с оригиналами tricone.jpg и pdc.jpg')
    parser.add_argument('--soffice', default='soffice', help='Путь к LibreOffice Impress')
    args = parser.parse_args()
    template = args.template.resolve(strict=True)
    if template.suffix.lower() != '.ppt':
        parser.error('Укажите исходный файл .ppt')
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='texbur-6a-') as temporary:
        temp = Path(temporary).resolve()
        if args.photos is None:
            for name, url in photos.items():
                request = Request(url, headers={'User-Agent': 'TexburPresentation/1.0 (educational sourcing)'})
                with urlopen(request, timeout=30) as source, (temp / name).open('wb') as photo:
                    shutil.copyfileobj(source, photo)
        profile = temp / 'lo-profile'
        converted = convert(args.soffice, profile, template, temp, 'pptx')
        presentation = make_slides(Presentation(converted), args.photos or temp)
        target = output / 'Пробные_слайды_6А.pptx'
        presentation.save(target)
        convert(args.soffice, profile, target, output, 'pdf')


if __name__ == '__main__':
    main()
