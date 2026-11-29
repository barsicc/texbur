"""Сборка редактируемой презентации на предоставленном преподавателем мастере."""

import argparse
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from urllib.request import Request, urlopen

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from собрать_пробы import (
    convert, gray, ink, line, line_gray, make_slides, muted, photos,
    polygon, rect, red, shape, shell, source, teal, text,
)

TITLE = 'Математические модели процесса бурения'
FILE_STEM = TITLE.replace(' ', '_')
LIGHT_TEAL = 'D9E8E8'
LIGHT_RED = 'F0E0D9'
ROCK = 'DDD6C9'
CENTER = PP_ALIGN.CENTER
WIDTH = 8.98
LEFT = .50


def caption(slide, value, y=6.05, h=.69, size=16, accent=None):
    rect(slide, LEFT, y, WIDTH, h, gray)
    if accent is not None:
        rect(slide, LEFT, y, .055, h, accent)
    text(slide, value, .66, y+.05, 8.63, h-.10, size, leading=1.13)


def box(slide, value, x, y, w, h, fill=gray, size=17, tint=ink, bold=False, align=CENTER):
    rect(slide, x, y, w, h, fill)
    text(slide, value, x+.09, y+.04, w-.18, h-.08, size, tint, bold, align, leading=1.12)


def arrow(slide, x1, y1, x2, y2, tint=muted):
    line(slide, x1, y1, x2, y2, tint, 1.45, arrow=True)


def circle(slide, x, y, diameter, fill, border=None):
    return shape(slide, MSO_SHAPE.OVAL, x, y, diameter, diameter, fill, border)


def notation(slide, parts, x, y, w, h, size=28, tint=ink):
    field = text(slide, '', x, y, w, h, size, tint, True)
    paragraph = field.text_frame.paragraphs[0]
    first = paragraph.runs[0]
    for value, shift in parts:
        run = paragraph.add_run()
        run.text = value
        run.font.name = 'Arial'
        run.font.size = Pt(size if shift == 0 else size*.72)
        run.font.bold = True
        run.font.color.rgb = first.font.color.rgb
        if shift:
            run._r.get_or_add_rPr().set('baseline', str(shift))
    return field


def technical_header(slide, title, subtitle, size):
    shell(slide, title, subtitle)
    headline = next(obj for obj in slide.shapes if obj.has_text_frame and obj.text == title)
    headline.text_frame.paragraphs[0].runs[0].font.size = Pt(size)


def title_slide(slide):
    rect(slide, 1.79, .43, 7.98, 1.34, gray)
    rect(slide, 1.79, .43, .078, 1.34, teal)
    text(slide, 'РГУ нефти и газа (НИУ)\nимени И. М. Губкина', 2.04, .56, 7.50, .72, 23, bold=True)
    text(slide, 'Технология бурения скважин', 2.06, 1.37, 7.40, .28, 16, muted)
    rect(slide, .53, 2.35, 8.94, 2.49, gray)
    rect(slide, .53, 2.35, .09, 2.49, teal)
    text(slide, 'Математические модели\nпроцесса бурения', .84, 2.65, 8.36, 1.30, 39, bold=True, leading=1.00)
    text(slide, 'Роторное бурение нефтегазовых скважин', .88, 4.19, 8.32, .34, 20, muted)
    rect(slide, .53, 5.23, 8.94, 1.43, gray)
    text(slide, 'Выполнил(а) _____________________\nГруппа __________', .82, 5.53, 4.40, .75, 17, leading=1.22)
    text(slide, 'Преподаватель ________________\n2026', 5.39, 5.53, 3.83, .75, 16, leading=1.22)


def scope(slide):
    shell(slide, 'Что рассчитывают модели бурения', 'Процесс, расчётный выход и наблюдение для проверки')
    columns = [.64, 3.13, 6.10]
    for x, label in zip(columns, ('Процесс', 'Что рассчитывают', 'Что наблюдают')):
        text(slide, label, x, 2.23, 2.98, .30, 16, teal, True)
    rows = [
        ('Углубление', 'Механическая скорость', 'Глубина и время'),
        ('Динамика долота', 'Обороты и ускорения', 'Записи забойных датчиков'),
        ('Циркуляция', 'Давление и вынос шлама', 'Давление и признаки очистки'),
        ('Рейс', 'Проходка и ресурс', 'Время работы и осмотр долота'),
    ]
    for idx, values in enumerate(rows):
        y = 2.70 + .77*idx
        box(slide, values[0], .50, y, 2.27, .58, LIGHT_TEAL if idx==0 else gray, 17, teal if idx==0 else ink, True, PP_ALIGN.LEFT)
        text(slide, values[1], 3.13, y, 2.62, .58, 16)
        text(slide, values[2], 6.10, y, 3.32, .58, 16)
        arrow(slide, 2.81, y+.29, 3.01, y+.29, teal)
        arrow(slide, 5.77, y+.29, 5.98, y+.29)
    caption(slide, 'Измерение должно соответствовать выходу модели.\nДатчик давления даёт давление на своей глубине.', y=5.89, h=.83)
    source(slide, 'Примеры моделей и наблюдений [1–6]')


def classification(slide):
    technical_header(slide, 'Как устроены математические модели', 'Три способа связать физику и наблюдения', 26)
    cards = [
        ('Физическая', 'Механизм', 'Баланс или закон\nконтакта', 'Параметры\nпо измерениям', 'Моменты на долоте', teal),
        ('Эмпирическая', 'Наблюдения', 'Подгонка\nзависимости', 'Прогноз\nв изученном диапазоне', 'Степенная регрессия', muted),
        ('Гибридная', 'Базовая модель', 'Расчёт ошибки\nпо данным', 'Уточнённый\nпрогноз', 'База + случайный лес', red),
    ]
    for k, (heading, origin, method, result, example, tint) in enumerate(cards):
        x = .50 + 3.04*k
        text(slide, heading, x+.10, 2.24, 2.70, .39, 21, tint, True, CENTER)
        for y, value in [(2.83, origin), (3.65, method), (4.47, result)]:
            box(slide, value, x, y, 2.90, .64, gray, 16)
        arrow(slide, x+1.45, 3.49, x+1.45, 3.63, tint)
        arrow(slide, x+1.45, 4.31, x+1.45, 4.45, tint)
        text(slide, example, x+.06, 5.28, 2.78, .45, 15, tint, True, CENTER)
    caption(slide, 'Во всех трёх подходах прогноз сопоставляют с наблюдаемой величиной.')
    source(slide, 'Примеры моделей [1, 7, 8, 11]')


def contact(slide):
    shell(slide, 'От контакта к углублению за оборот', 'Кинематика долота и геометрия рабочих элементов')
    rect(slide, .50, 2.23, 8.98, 1.04, gray)
    text(slide, 'δ = 2πv/ω', .74, 2.42, 2.35, .53, 29, teal, True)
    line(slide, 2.80, 2.41, 2.80, 3.09, line_gray)
    line(slide, 4.70, 2.41, 4.70, 3.09, line_gray)
    text(slide, '1 оборот', 2.81, 2.46, 1.15, .28, 14, teal, True, CENTER)
    arrow(slide, 3.10, 2.87, 3.65, 2.87, teal)
    arrow(slide, 4.02, 2.48, 4.02, 3.02, red)
    text(slide, 'δ', 4.17, 2.60, .28, .25, 16, red, True)
    text(slide, 'δ  углубление, м/оборот  ·  v  осевая скорость, м/с\nω  угловая скорость, рад/с\nСкорости постоянны, ω > 0', 4.91, 2.32, 4.39, .86, 12.5, leading=1.15)
    line(slide, 5.02, 3.48, 5.02, 5.88, line_gray)
    text(slide, 'Шарошка: внедрение и скол', .62, 3.39, 4.24, .38, 18, teal, True)
    text(slide, 'PDC: резание и трение', 5.21, 3.39, 4.14, .38, 18, teal, True)
    rect(slide, .65, 4.94, 4.08, .85, ROCK)
    polygon(slide, [(2.27,4.2),(2.88,4.2),(2.78,4.94),(2.58,5.32),(2.38,4.94)], LIGHT_TEAL, teal)
    polygon(slide, [(1.96,4.94),(2.22,4.94),(2.38,5.15)], LIGHT_RED, red)
    polygon(slide, [(2.99,4.94),(3.23,4.94),(2.80,5.19)], LIGHT_RED, red)
    arrow(slide, 2.58, 3.84, 2.58, 4.16, teal)
    text(slide, 'Нагрузка', 2.75, 3.86, 1.37, .27, 14, teal)
    arrow(slide, 1.46, 4.45, 2.00, 4.96, red)
    text(slide, 'Скол', .90, 4.33, .65, .29, 14, red)
    line(slide, 2.60, 5.32, 3.44, 5.32, red, .85, dashed=True)
    line(slide, 3.44, 4.94, 3.44, 5.32, red, 1.15)
    text(slide, 'Глубина\nвнедрения', 3.55, 4.91, 1.08, .51, 12.5, red)
    polygon(slide, [(5.26,5.09),(6.92,5.09),(7.77,4.68),(9.33,4.68),(9.33,5.79),(5.26,5.79)], ROCK, 'B9AA98')
    polygon(slide, [(6.37,4.16),(6.71,4.00),(7.48,4.91),(7.27,5.02),(7.08,5.02)], LIGHT_TEAL, teal)
    polygon(slide, [(7.37,4.92),(7.57,4.38),(7.73,4.53),(7.58,4.83)], LIGHT_RED, red)
    arrow(slide, 7.13, 4.02, 7.96, 4.02, teal)
    text(slide, 'Движение резца', 8.08, 3.89, 1.22, .30, 12.0, teal)
    line(slide, 5.64, 4.68, 7.71, 4.68, red, .85, dashed=True)
    line(slide, 5.67, 4.68, 5.67, 5.09, red, 1.2)
    text(slide, 'Толщина\nсреза', 5.76, 4.79, 1.04, .47, 12.5, red)
    arrow(slide, 8.27, 5.51, 7.34, 5.03, red)
    text(slide, 'Площадка износа', 7.87, 5.45, 1.39, .27, 12.0, red)
    caption(slide, 'δ описывает ход всего долота. Толщина среза зависит от расположения резцов.')
    source(slide, 'Кинематика и схемы контакта [3, 4, 7]')


def power_law(slide):
    technical_header(slide, 'Степенная модель механической скорости', 'Четыре измеряемых входа и прогноз углубления', 24)
    inputs = [('D', 'Глубина, м'), ('W', 'Нагрузка, кН'), ('n', 'Обороты долота, об/мин'), ('Q', 'Расход, л/мин')]
    for i, (symbol, label) in enumerate(inputs):
        x = .50 + 2.28*i
        rect(slide, x, 2.29, 2.14, .84, gray)
        text(slide, symbol, x+.10, 2.36, 1.94, .36, 24, teal, True, CENTER)
        text(slide, label, x+.04, 2.80, 2.06, .22, 12.2, ink, align=CENTER)
        arrow(slide, x+1.07, 3.15, x+1.07, 3.38, teal)
    rect(slide, .50, 3.42, 8.98, 1.12, LIGHT_TEAL)
    notation(slide, [('V̂₀ = a₁ D', 0), ('a₂', 35000), (' W', 0), ('a₅', 35000), (' n', 0), ('a₆', 35000), (' Q', 0), ('a₈', 35000)], .85, 3.61, 5.68, .61, 29, teal)
    text(slide, 'Прогноз, м/ч', 6.91, 3.87, 2.24, .30, 18, teal, True)
    text(slide, 'a₁ задаёт масштаб. Показатели степеней задают относительный отклик.', .70, 4.71, 8.70, .40, 16)
    box(slide, '+1% к нагрузке W', .63, 5.31, 3.15, .50, gray, 17, teal, True)
    arrow(slide, 3.90, 5.56, 4.23, 5.56, teal)
    box(slide, '≈ a₅% к прогнозу', 4.36, 5.31, 3.15, .50, gray, 17, teal, True)
    text(slide, 'При прочих\nравных', 7.68, 5.30, 1.70, .50, 14, muted, leading=1.10)
    caption(slide, 'Коэффициенты калибруют в диапазоне наблюдавшихся режимов.')
    source(slide, 'Степенная база Соареса в записи Jiao [8]. Многофакторный подход [11].')


def studies(slide):
    shell(slide, 'Как учитывают породу и износ', 'Три наблюдения помогают разделить причины изменения скорости')
    rows = [
        ('Стенд PDC [14]', 'Одна порода в серии.\n57 об/мин, нагрузка 6–14 кН.', 'Углубление за оборот\nописали экспонентой.\nОтклик зависел от породы.'),
        ('Три песчаника [15]', 'Нижняя граница показателя\nнагрузки в подгонке: 0,5 → 1.', 'Ошибка выросла у всех\nтрёх моделей. Отклик зависит\nот условия подгонки.'),
        ('Долото после рейса [16]', 'Осмотр после подъёма даёт\nоценку конечного износа.', 'Этой оценкой калибровали\nмодель. Ход износа внутри\nрейса остаётся расчётным.'),
    ]
    for i, (label, conditions, result) in enumerate(rows):
        y=2.33+1.43*i
        rect(slide, .50, y, 8.98, 1.22, gray if i%2==0 else 'EFEFEE')
        rect(slide, .50, y, .06, 1.22, teal)
        text(slide, label, .70, y+.08, 4.27, .29, 16.5, teal, True)
        text(slide, conditions, .70, y+.45, 4.18, .60, 14.5, leading=1.11)
        arrow(slide, 5.05, y+.64, 5.40, y+.64, teal)
        text(slide, result, 5.56, y+.17, 3.73, .90, 14.1, leading=1.13)
    source(slide, 'Стендовые опыты [14]. Промысловая подгонка и оценка износа [15, 16].')


def hybrid(slide):
    shell(slide, 'Гибридный прогноз с поправкой', 'Случайный лес оценивает ошибку степенной модели')
    text(slide, 'Обучение', .57, 2.24, 1.85, .36, 18, teal, True)
    text(slide, 'Прогноз нового метра', .57, 3.75, 3.65, .36, 18, teal, True)
    locations = [.50, 3.60, 6.70]
    for y, values in [
        (2.74, ('Наблюдаемая\nскорость', 'Наблюдение минус\nбазовый прогноз', 'Обучение леса\nна остатках')),
        (4.22, ('Доступные входы\nи базовая скорость', 'Оценка остатка\nслучайным лесом', 'База плюс\nоценённый остаток')),
    ]:
        for i,value in enumerate(values):
            box(slide, value, locations[i], y, 2.78, .82, LIGHT_TEAL if i==2 else gray, 16)
        arrow(slide, 3.31, y+.41, 3.55, y+.41, teal)
        arrow(slide, 6.41, y+.41, 6.65, y+.41, teal)
    text(slide, 'V̂ = V̂₀ + r̂', .59, 5.23, 3.04, .58, 31, teal, True)
    text(slide, 'V̂  итоговый прогноз  ·  V̂₀  степенная база\nr̂  оценка остатка  ·  все величины в м/ч', 3.54, 5.26, 5.73, .60, 15, leading=1.13)
    caption(slide, 'Другие гибриды учитывают физику в обучении через мягкие штрафы.')
    source(slide, 'Поправка к степенной базе [8]. Физические ограничения при обучении [9, 17].')


def revise_chart(slide):
    old = 'Jiao и соавт. [8] · Случайное разбиение записей 80/20'
    field = next(obj for obj in slide.shapes if obj.has_text_frame and obj.text==old)
    field._element.getparent().remove(field._element)
    text(slide, 'Случайное разделение данных:\n80% — обучение, 20% — проверка', 2.05, 1.07, 7.40, .61, 16, muted, leading=1.06)


def late_interval(slide):
    shell(slide, 'Что меняется на позднем участке', 'Два способа проверить модели на данных одной скважины')
    box(slide, 'Обучение', 6.55, 2.23, 1.35, .38, LIGHT_TEAL, 13.5, teal, True)
    box(slide, 'Проверка', 8.02, 2.23, 1.35, .38, LIGHT_RED, 13.5, red, True)
    protocols = [('Случайное разделение', 2.88, {2, 6}), ('Последовательно по глубине', 4.00, {8, 9})]
    for label, y, testing in protocols:
        text(slide, label, .54, y, 3.38, .43, 17, ink, True)
        for idx in range(10):
            rect(slide, 4.11+idx*.535, y+.02, .48, .42, LIGHT_RED if idx in testing else LIGHT_TEAL, red if idx in testing else teal)
    text(slide, 'Первые 80% записей', 4.13, 4.49, 3.56, .27, 13.5, teal)
    text(slide, 'Последние 20%', 7.93, 4.49, 1.50, .27, 13.5, red, align=PP_ALIGN.RIGHT)
    arrow(slide, 4.10, 4.95, 9.42, 4.95)
    text(slide, 'Глубина по стволу · условная схема', 4.10, 5.01, 5.32, .27, 13.5, muted, align=CENTER)
    text(slide, 'RMSE  среднеквадратическая ошибка   ·   MAPE  средняя абсолютная относительная ошибка', .62, 5.42, 8.77, .24, 12.6, muted)
    caption(slide, 'На позднем участке степенная база точнее леса и гибрида по RMSE и MAPE.\nПроверка по глубине имитирует прогноз следующего интервала по пройденному.', y=5.79, h=.92, size=15.5, accent=teal)
    source(slide, 'Jiao и соавт. [8, рис. 31]. На схеме показан порядок разделения.', 'https://doi.org/10.1038/s41598-024-56640-y')


def adaptive(slide):
    technical_header(slide, 'Как модель адаптируется по ходу проходки', 'Модель остатка обновляют по уже пройденным точкам', 24)
    labels = ['Прогноз', 'Проходка', 'Измеренная\nскорость', 'Местная\nошибка', 'Обновление\nокна']
    for i, label in enumerate(labels):
        x = .50+1.81*i
        box(slide, label, x, 2.39, 1.72, .78, LIGHT_TEAL if i in (0,4) else gray, 14.9, bold=i in (0,4))
        if i < len(labels)-1:
            arrow(slide, x+1.73, 2.78, x+1.80, 2.78, teal)
    line(slide, 8.60, 3.20, 8.60, 3.50, teal)
    line(slide, 8.60, 3.50, 1.37, 3.50, teal)
    arrow(slide, 1.37, 3.50, 1.37, 3.20, teal)
    text(slide, 'Следующий прогноз с учётом локальной поправки', 1.56, 3.61, 6.88, .28, 13.8, muted, align=CENTER)
    for x, label, figures in [(.50, 'Среднеквадратическая ошибка', '5,98 → 5,13 м/ч'), (5.10, 'Средняя абсолютная ошибка', '2,90 → 1,67 м/ч')]:
        rect(slide, x, 4.21, 4.38, 1.26, gray)
        text(slide, label, x+.12, 4.34, 4.14, .37, 15.1, ink, align=CENTER)
        text(slide, figures, x+.14, 4.80, 4.10, .45, 25, teal, True, CENTER)
    caption(slide, 'Скважина Ma51X, последовательный архивный опыт.\nОкно в 200 наблюдений подобрали на том же ряду.', y=5.85, h=.87)
    source(slide, 'Li и соавт. [10, рис. 19]', 'https://doi.org/10.1016/j.petsci.2026.05.043')


def dynamics(slide):
    technical_header(slide, 'Динамика долота: остановка и разгон', 'Разность моментов задаёт угловое ускорение', 26)
    rect(slide, .50, 2.25, 3.97, 1.09, LIGHT_TEAL)
    notation(slide, [('Jω̇ = M', 0), ('перед', -23000), (' − M', 0), ('сопр', -23000)], .65, 2.39, 3.68, .70, 24, teal)
    text(slide, 'J  момент инерции, кг·м²\nω̇  угловое ускорение, рад/с²\nМоменты от колонны и забоя, Н·м', .66, 3.42, 3.70, .91, 14.5, leading=1.20)
    box(slide, 'Привод', .59, 4.62, 1.07, .43, gray, 13.5, bold=True)
    box(slide, 'Упругая\nколонна', 1.90, 4.52, 1.28, .63, gray, 13.0, bold=True)
    box(slide, 'Долото', 3.41, 4.62, .98, .43, gray, 13.5, bold=True)
    arrow(slide, 1.69, 4.83, 1.87, 4.83, teal)
    arrow(slide, 3.20, 4.83, 3.39, 4.83, teal)
    text(slide, 'Колонна накапливает энергию\nпри закручивании.', .62, 5.14, 3.70, .56, 14.5, muted)
    text(slide, 'Мгновенная частота вращения', 4.87, 2.31, 4.56, .32, 16, teal, True)
    x0,y0,xm = 5.10,5.01,9.27
    arrow(slide, x0, y0, xm, y0)
    arrow(slide, x0, y0, x0, 2.89)
    line(slide, x0, 4.33, 9.17, 4.33, teal, 1.18, dashed=True)
    points = [(5.12,5.00),(5.47,5.00),(6.03,3.30),(6.66,5.00),(6.99,5.00),(7.57,3.30),(8.20,5.00),(8.52,5.00),(9.13,3.30)]
    for a,b in zip(points, points[1:]):
        line(slide, *a,*b,red,2.3)
    text(slide, '0', 4.86, 4.89, .20, .21, 12, muted)
    line(slide, 7.93, 2.89, 8.29, 2.89, teal, 1.18, dashed=True)
    text(slide, 'Среднее', 8.45, 2.78, .86, .23, 12.5, teal)
    text(slide, 'Остановка', 5.16, 5.10, 1.15, .22, 12.5, red)
    text(slide, 'Разгон', 6.19, 3.20, .75, .22, 12.5, red)
    text(slide, 'Время', 8.77, 5.10, .58, .22, 12.5, muted)
    text(slide, 'Условный график', 5.11, 5.48, 3.91, .24, 12.8, muted)
    caption(slide, 'Модель Huang передала общий характер осевых и боковых ускорений.\nЛокальные пики были занижены. Проверка по забойным измерениям.', y=5.88, h=.86, size=15.3)
    source(slide, 'Баланс моментов и сопоставление с измерениями [1, рис. 6].', 'https://doi.org/10.1016/j.petsci.2026.04.001')


def hydraulics(slide):
    technical_header(slide, 'Гидравлика: давление и вынос шлама', 'Давление и транспорт частиц требуют разных расчётов', 26)
    text(slide, 'Кольцевое пространство', .59, 2.24, 4.20, .32, 17, teal, True)
    polygon(slide, [(1.47,2.96),(2.19,2.96),(4.43,4.60),(3.74,5.16)], 'DCE9EB', teal)
    polygon(slide, [(1.73,2.96),(1.93,2.96),(4.17,4.81),(4.00,4.96)], '87979D', muted)
    arrow(slide, 3.82, 4.30, 2.72, 3.49, teal)
    text(slide, 'Восходящий поток', 2.42, 2.69, 1.92, .26, 13.2, teal)
    arrow(slide, 3.51, 4.82, 2.46, 3.93, teal)
    for x, y in [(3.60,4.25),(3.40,4.65),(3.12,4.54),(2.91,4.11),(2.53,3.78)]:
        circle(slide, x, y, .065, red)
    line(slide, 1.04, 2.98, 1.04, 4.98, muted, 1.15)
    line(slide, 1.04, 2.98, 1.24, 2.98, muted)
    line(slide, 1.04, 4.98, 1.24, 4.98, muted)
    text(slide, 'H', .64, 3.84, .32, .28, 18, teal, True)
    text(slide, 'H  вертикальная глубина, м', .62, 5.13, 4.31, .28, 14, muted)
    text(slide, 'Гидростатика + потери вдоль потока', .62, 5.50, 4.38, .33, 15, teal, True)
    line(slide, 4.96, 2.31, 4.96, 5.82, line_gray)
    text(slide, 'Полевой эпизод [5]', 5.20, 2.25, 4.13, .33, 17, teal, True)
    text(slide, 'Эквивалентная циркуляционная плотность\nфунт/гал (США)', 5.20, 2.75, 4.14, .57, 14.0, muted)
    for y, label, num, tint in [(3.49,'Расчёт при 740 гал/мин','≈ 13,7',teal),(4.18,'Измерение при том же расходе','14,3',red),(4.87,'Измерение после промывки','≈ 13,7',teal)]:
        rect(slide, 5.15, y, 4.32, .53, gray)
        text(slide, label, 5.25, y+.07, 3.02, .39, 13.1)
        text(slide, num, 8.23, y+.07, 1.12, .39, 17, tint, True, PP_ALIGN.RIGHT)
    caption(slide, 'Вынос шлама зависит от скорости потока, наклона и реологии раствора [2].', y=6.04, h=.68, size=15.6)
    source(slide, 'Расчёт и забойные измерения Roy–Power [5, рис. 1].', 'https://www.aade.org/application/files/9315/7295/5855/AADE-02-DFWM-HO-37.pdf')


def validation(slide):
    shell(slide, 'Что можно проверить по данным', 'У каждой модели свой выход и свои ограничения')
    headers = [(.50,2.01,'Выход'),(2.58,2.72,'Что измеряют'),(5.37,4.11,'Что ограничивает вывод')]
    for x,w,label in headers:
        box(slide, label, x, 2.27, w,.48, LIGHT_TEAL, 16, teal, True, PP_ALIGN.LEFT)
    rows = [
        ('Углубление', 'Глубину и время\nна новом участке', 'Состав входов, доступных\nк моменту прогноза'),
        ('Энергия', 'Забойный момент\nи скорость', 'Источник роста энергии уточняют\nпо породе, износу и очистке'),
        ('Динамика', 'Ускорения и\nмгновенные обороты', 'Пики чувствительны\nк закону контакта'),
        ('Гидравлика', 'Давление на\nглубине датчика', 'Вынос частиц проверяют\nпо дополнительным признакам'),
    ]
    for i,row in enumerate(rows):
        y = 2.91+.80*i
        for (x,w,_), label in zip(headers,row):
            box(slide, label, x, y, w,.70, gray if i%2==0 else 'EFEFEE', 15, ink, x==.50, PP_ALIGN.LEFT)
    caption(slide, 'Для прогноза на новом интервале отложите его данные до проверки.', y=6.21, h=.57, size=15.0)
    source(slide, 'Полевые измерения и способы проверки [1, 2, 5, 8, 12].')


def regime(slide):
    shell(slide, 'Один режим, несколько моделей', 'Условный пример: повышение нагрузки при той же подаче')
    box(slide, 'Повышение нагрузки', .50, 2.28, 2.62,.65, LIGHT_TEAL, 15.2, teal,True)
    box(slide, 'Расчётная прибавка\nскорости', 3.68, 2.28, 2.62,.65, gray, 15.2)
    box(slide, 'Больше шлама\nпри том же диаметре', 6.86, 2.28, 2.62,.65, gray, 15.2)
    arrow(slide, 3.17, 2.61, 3.63, 2.61, teal)
    arrow(slide, 6.35, 2.61, 6.81, 2.61, teal)
    caption(slide, 'Проверить колебания долота, допустимое давление и вынос шлама.', y=3.27, h=.64, size=16.7)
    cards = [
        (.50, 'Запаса выноса мало', 'Оценить повышение расхода.\nЕсли давление превысит границу,\nсохранить исходный режим.', LIGHT_RED, red),
        (5.10,'Запас выноса неизвестен', 'Уточнить состояние очистки.\nПосле проверки сопоставить\nоба режима.', LIGHT_TEAL, teal),
    ]
    for x, title, body, fill, tint in cards:
        arrow(slide, x+2.19, 4.00, x+2.19, 4.25, tint)
        rect(slide, x, 4.32, 4.38, 1.55, gray)
        rect(slide, x, 4.32, 4.38, .44, fill)
        text(slide, title, x+.13, 4.36, 4.12, .32, 16.3, tint, True)
        text(slide, body, x+.13, 4.87, 4.10, .85, 14.9, leading=1.13)
    caption(slide, 'Давление проверяют на критических глубинах по стволу.', y=6.12, h=.60, size=15.5)
    source(slide, 'Модели углубления, динамики и циркуляции [1, 2, 5, 8].')


def conclusions(slide):
    shell(slide, 'Выводы', 'Что определяет полезность математической модели')
    rows = [
        ('Физика', 'Внедрение, резание и трение определяют\nструктуру контактной модели.', teal),
        ('Проверка', 'Сравнение моделей зависит от метрики,\nинтервала и доступных входов.', muted),
        ('Применение', 'Скорость, колебания, давление и вынос\nшлама оценивают по своим наблюдениям.', red),
    ]
    for i, (label, body, tint) in enumerate(rows):
        y = 2.34+1.12*i
        rect(slide, .50,y, 8.98,.89, gray)
        rect(slide, .50,y,.064,.89,tint)
        text(slide, label,.73,y+.12,2.45,.63,20,tint,True)
        text(slide, body,3.07,y+.11,6.20,.65,16.8,leading=1.12)
    caption(slide, 'Совместный расчёт позволяет обосновать, какие варианты проверять в поле.', y=6.02,h=.69,size=15.5)


REFERENCES = [
    ('Huang J.-C. et al.', 'Axial-torsional-lateral vibration model of drill bit considering axial and lateral cutting effects.', 'Petroleum Science, 2026, 23(8), 4792–4809.', '10.1016/j.petsci.2026.04.001'),
    ('Tomren P. H., Iyoho A. W., Azar J. J.', 'Experimental Study of Cuttings Transport in Directional Wells.', 'SPE Drilling Engineering, 1986, 1(1), 43–56.', '10.2118/12123-PA'),
    ('Rashidi B., Hareland G., Wu Z.', 'New Approach in Real-Time Bit Wear Prediction.', 'ADIPEC, 2010, SPE-136008-MS.', '10.2118/136008-MS'),
    ('Motahhari H. R.', 'Improved Drilling Efficiency Technique Using Integrated PDM and PDC Bit Parameters.', 'Master’s thesis, Univ. of Calgary, 2008.', 'ISBN 978-0-494-44620-1'),
    ('Roy S., Power D.', 'Using Real-Time Hydraulics Modeling to Complement Annular-Pressure-While-Drilling Data.', 'AADE, Houston, 2002. AADE-02-DFWM-HO-37.', 'https://www.aade.org/application/files/9315/7295/5855/AADE-02-DFWM-HO-37.pdf'),
    ('Балицкий В. П., Храброва О. Ю.', 'Технологические расчеты на персональном компьютере при бурении глубоких скважин.', '2-е изд. М.: РГУ нефти и газа, 2007. 93 с.', ''),
    ('Detournay E., Defourny P.', 'A phenomenological model for the drilling action of drag bits.', 'Int. J. Rock Mech. Min. Sci., 1992, 29(1), 13–23.', '10.1016/0148-9062(92)91041-3'),
    ('Jiao S. et al.', 'Hybrid physics-machine learning models for predicting rate of penetration in the Halahatang oil field, Tarim Basin.', 'Scientific Reports, 2024, 14, 5957.', '10.1038/s41598-024-56640-y'),
    ('Pei Z.-J. et al.', 'Drilling knowledge constrained deep learning for autonomous drilling optimization in deep geological formations.', 'Petroleum Science, 2026, 23(11), 7230–7248.', '10.1016/j.petsci.2026.06.024'),
    ('Li X.-Y. et al.', 'Online residual correction and hybrid modeling framework for cross-regional rate-of-penetration prediction.', 'Petroleum Science, 2026, 23(10), 6319–6340.', '10.1016/j.petsci.2026.05.043'),
    ('Bourgoyne A. T. Jr., Young F. S. Jr.', 'A Multiple Regression Approach to Optimal Drilling and Abnormal Pressure Detection.', 'Soc. Pet. Eng. J., 1974, 14(4), 371–384.', '10.2118/4238-PA'),
    ('Teale R.', 'The Concept of Specific Energy in Rock Drilling.', 'Int. J. Rock Mech. Min. Sci., 1965, 2(1), 57–73.', '10.1016/0148-9062(65)90022-7'),
    ('Хошро С., Табатабаи Моради С. Ш.', 'Метод оптимизации, основанный на концепции удельной механической энергии, для повышения производительности бурения: пример практического применения.', 'Записки Горного института, 2025, 276(1), 51–66.', 'https://pmi.spmi.ru/pmi/article/view/16605?setLocale=ru_RU'),
    ('Xiao Y. et al.', 'Experimental Study on the Rate of Penetration Equation of Polycrystalline Diamond Composite Bits.', 'J. Eng. Sci. Technol. Rev., 2025, 18(6), 53–60.', '10.25103/jestr.186.06'),
    ('Soares C., Daigle H., Gray K.', 'Evaluation of PDC Bit ROP Models and the Effect of Rock Strength on Model Coefficients.', 'J. Nat. Gas Sci. Eng., 2016, 34, 1225–1236.', '10.1016/j.jngse.2016.08.012'),
    ('Alhalboosi A. S., AlAwad M. N. J., Khamis M. A.', 'A Novel Rate of Penetration Prediction Model Integrating Log-Derived Geomechanical Properties and Physically Motivated Energy Parameters for Heterogeneous Formations.', 'Applied Sciences, 2026, 16(15), 7383.', '10.3390/app16157383'),
    ('He M. et al.', 'A novel method for drilling rate of penetration prediction and transfer generalization based on physics-informed neural networks.', 'Petroleum Science, 2026, 23(7), 4009–4033.', '10.1016/j.petsci.2026.03.010'),
]


def bibliography(slide, ids, page):
    from textwrap import wrap

    shell(slide, f'Использованные источники ({page}/2)', 'Доступные оригиналы открываются по именам авторов')
    line(slide, 5.00, 2.24, 5.00, 6.99, line_gray)
    for column, indexes in enumerate(ids):
        x = .51+4.61*column
        y = 2.24
        for ref in indexes:
            author, title, edition, identifier = REFERENCES[ref-1]
            rows = wrap(title, width=47 if ref in (6, 13) else 55, break_long_words=False)
            url = f'https://doi.org/{identifier}' if identifier.startswith('10.') else identifier if identifier.startswith('https') else None
            if ref==4:
                edition += '  ' + identifier
            title_height = .168*len(rows)
            text(slide, f'[{ref}] {author}', x, y, 4.34, .24, 12.0, teal, True, href=url)
            text(slide, '\n'.join(rows), x, y+.25, 4.34, title_height, 10.85, leading=1.02)
            text(slide, edition, x, y+.26+title_height, 4.34, .19, 10.1, muted)
            y += (.62 if page==1 else .54)+title_height
            if ref != indexes[-1]:
                line(slide, x, y-.025, x+4.34, y-.025, line_gray, .55)


def assemble(prs):
    if len(prs.slides) != 3 or (prs.slide_width, prs.slide_height) != (Inches(10), Inches(7.5)):
        raise ValueError('Требуются три принятые пробы на исходном мастере 4:3')
    layout = prs.slides[0].slide_layout
    if any(slide.slide_layout != layout or slide.has_notes_slide for slide in prs.slides):
        raise ValueError('У проб должен быть один макет и должны отсутствовать заметки')
    slide_ids = prs.slides._sldIdLst
    pilots = dict(zip((4, 7, 10), list(slide_ids)))
    revise_chart(prs.slides[2])
    builders = [
        title_slide, scope, classification, None, contact, power_law, None, studies,
        hybrid, None, late_interval, adaptive, dynamics, hydraulics, validation, regime,
        conclusions,
        lambda s: bibliography(s, ((1,2,3,4),(5,6,7,8)), 1),
        lambda s: bibliography(s, ((9,10,11,12,13),(14,15,16,17)), 2),
    ]
    order = []
    for number, builder in enumerate(builders, 1):
        if builder is None:
            order.append(pilots[number])
        else:
            builder(prs.slides.add_slide(layout))
            order.append(slide_ids[-1])
    for item in order:
        slide_ids.append(item)
    properties = prs.core_properties
    for field in ('author','last_modified_by','comments','identifier','keywords','version','category'):
        setattr(properties, field, '')
    properties.title = TITLE
    properties.subject = 'Технология бурения скважин'
    return prs


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path, help='Исходный .ppt преподавателя или принятые три пробы в .pptx')
    parser.add_argument('output', type=Path, help='Каталог вне Git для полной презентации и PDF')
    parser.add_argument('--photos', type=Path, help='Каталог с tricone.jpg и pdc.jpg при сборке из .ppt')
    parser.add_argument('--soffice', default='soffice', help='Путь к LibreOffice Impress')
    args = parser.parse_args()
    input_path = args.input.resolve(strict=True)
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='texbur-slides-') as temporary:
        temp = Path(temporary).resolve()
        profile = temp / 'office'
        if input_path.suffix.lower() == '.ppt':
            if args.photos is None:
                for name, url in photos.items():
                    request = Request(url, headers={'User-Agent':'TexburPresentation/1.0 (educational sourcing)'})
                    with urlopen(request, timeout=30) as incoming, (temp/name).open('wb') as image:
                        shutil.copyfileobj(incoming, image)
            base = make_slides(Presentation(convert(args.soffice, profile, input_path, temp, 'pptx')), args.photos or temp)
        elif input_path.suffix.lower() == '.pptx':
            base = Presentation(input_path)
        else:
            parser.error('Формат входа должен быть .ppt или .pptx')
        target = temp / f'{FILE_STEM}.pptx'
        assemble(base).save(target)
        exported = convert(args.soffice, profile, target, temp, 'pdf')
        shutil.copyfile(exported, output / exported.name)
        shutil.copyfile(target, output / target.name)


if __name__=='__main__':
    main()
