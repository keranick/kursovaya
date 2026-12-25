from docx import Document
from docx.shared import Inches
from copy import deepcopy
from PIL import Image,ImageDraw,ImageFont
from docx.oxml import OxmlElement
from pathlib import Path
D=Document('Курсовая_работа.docx'); ps=D.paragraphs
W,H=3000,1950
im=Image.new('RGB',(W,H),'white'); draw=ImageDraw.Draw(im)
f=ImageFont.truetype('C:/Windows/Fonts/arial.ttf',29); bold=ImageFont.truetype('C:/Windows/Fonts/arialbd.ttf',33)
boxes={
'ТипыОборудования':(40,70,['PK КодТипа: AUTOINCREMENT','Наименование: TEXT(100)','Описание: MEMO']),
'Организации':(40,410,['PK КодОрганизации: AUTOINCREMENT','Наименование: TEXT(150)','ИНН: TEXT(12)','КонтактноеЛицо: TEXT(100)','Телефон: TEXT(20)','Email: TEXT(100)','Адрес: TEXT(200)','Примечание: MEMO']),
'Сотрудники':(40,1100,['PK КодСотрудника: AUTOINCREMENT','Фамилия, Имя, Отчество: TEXT(50)','Должность: TEXT(50)','Телефон: TEXT(20)','Email: TEXT(100)','ДатаПриёма: DATETIME','Оклад: CURRENCY','Примечание: MEMO']),
'Оборудование':(1030,70,['PK КодОборудования: AUTOINCREMENT','FK КодТипа: LONG','FK КодОрганизации: LONG','Наименование: TEXT(150)','Производитель: TEXT(100)','СерийныйНомер: TEXT(50)','Стойка: TEXT(20)','Юнит: TEXT(10)','Статус: TEXT(50)','ДатаУстановки: DATETIME','Стоимость: CURRENCY','Примечание: MEMO']),
'IPАдреса':(1030,1070,['PK КодIP: AUTOINCREMENT','IPАдрес, МаскаПодсети, Шлюз: TEXT(45)','VLAN: TEXT(20)','ТипАдреса, Статус: TEXT(50)','Примечание: MEMO']),
'Подключения':(2020,70,['PK КодПодключения: AUTOINCREMENT','FK КодОборудования: LONG','FK КодОрганизации: LONG','FK КодСотрудника: LONG','FK КодIPАдреса: LONG','ТипПодключения: TEXT(50)','ДатаПодключения: DATETIME','Стоимость: CURRENCY','Статус: TEXT(50)','Примечание: MEMO']),
'Платежи':(2020,1030,['PK КодПлатежа: AUTOINCREMENT','FK КодПодключения: LONG','ДатаПлатежа: DATETIME','Сумма: CURRENCY','СпособОплаты: TEXT(50)','Назначение: TEXT(100)'])}
# Physical relations are listed explicitly below boxes so each FK mapping is unambiguous.
for name,(x,y,rows) in boxes.items():
 h=60+len(rows)*46; draw.rectangle((x,y,x+900,y+h),outline='#314b68',width=3,fill='white'); draw.rectangle((x,y,x+900,y+55),fill='#17365d'); draw.text((x+12,y+7),name,font=bold,fill='white')
 for i,row in enumerate(rows): draw.text((x+12,y+62+i*46),row,font=f,fill='black')
lines=['Связи 1:N (родительский ключ → внешний ключ):', 'ТипыОборудования.КодТипа → Оборудование.КодТипа;  Организации.КодОрганизации → Оборудование.КодОрганизации', 'Оборудование.КодОборудования → Подключения.КодОборудования;  Организации.КодОрганизации → Подключения.КодОрганизации', 'Сотрудники.КодСотрудника → Подключения.КодСотрудника;  IPАдреса.КодIP → Подключения.КодIPАдреса', 'Подключения.КодПодключения → Платежи.КодПодключения.  PK — первичный ключ; FK — внешний ключ.']
for i,t in enumerate(lines): draw.text((40,1655+i*48),t,font=f,fill='black')
img='coursework_graphics/physical_schema.png'; im.save(img)
r=ps[74].runs[0]; old=r._r.xpath('.//w:drawing')[0]; ext=old.xpath('.//wp:extent')[0]; cx,cy=int(ext.get('cx')),int(ext.get('cy')); old.getparent().remove(old); r.add_picture(img,width=cx,height=cy)
# Preserve caption run properties.
for p,new in [(ps[73],'Физическая структура таблиц, типы полей и связи базы данных представлены на рисунке 3.'),(ps[75],'Рисунок 3 – Физическая модель базы данных DataCenter')]:
 p.runs[0].text=new
 for run in p.runs[1:]: run.text=''

def insert_after(p, text):
 el=deepcopy(p._p)
 for child in list(el):
  if child.tag.endswith('}r') or child.tag.endswith('}hyperlink'): el.remove(child)
 run=deepcopy(p.runs[0]._r) if p.runs else OxmlElement('w:r')
 for child in list(run):
  if not child.tag.endswith('}rPr'): run.remove(child)
 t=OxmlElement('w:t'); t.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); t.text=text; run.append(t); el.append(run); p._p.addnext(el)
 from docx.text.paragraph import Paragraph
 return Paragraph(el,p._parent)
anchor=ps[83]
for s in [
'Для демонстрации нормализации рассмотрим исходную условную запись: подключение, данные организации, оборудования, сотрудника, IP-адреса и несколько платежей. Повторение реквизитов организации и оборудования в каждой строке платежа вызывало бы аномалии обновления и удаления. Исходная объединённая запись здесь является учебным примером, а не утверждением о прежней структуре файла.',
'Первая нормальная форма (1НФ): каждому полю соответствует одно значение, повторяющиеся платежи представлены отдельными строками таблицы «Платежи». Например, дата и сумма каждого платежа хранятся в отдельной записи с собственным кодом, а не в столбцах «Платёж1», «Платёж2».',
'Вторая нормальная форма (2НФ): в выделенных таблицах выбранные первичные ключи состоят из одного поля, поэтому неключевой атрибут не может зависеть от части такого ключа. Например, КодПлатежа определяет дату, сумму и ссылку на подключение; реквизиты подключения вынесены в отдельную таблицу. Проверка других возможных составных кандидатных ключей требует уточнения правил предметной области.',
'Третья нормальная форма (3НФ): сведения о типе оборудования и организации вынесены в отдельные таблицы, а в оборудовании сохранены ссылки на них. При принятых зависимостях КодТипа → Наименование типа и КодОрганизации → реквизиты организации их описания не зависят транзитивно от кода оборудования внутри его таблицы. Аналогично реквизиты подключения не повторяются в таблице платежей [12].',
'Окончательно подтвердить 3НФ для всей базы без полного перечня кандидатных ключей и функциональных зависимостей нельзя. В частности, если маска и шлюз определяются подсетью, их повторение у адресов указывает на возможную транзитивную зависимость; после уточнения правил предлагается выделить таблицу подсетей. Схема действующей базы при этом не изменялась.']:
 anchor=insert_after(anchor,s)
# Exact saved SQL from project creation script.
import re
src=Path('coursework_sql/create.ps1').read_text(encoding='utf-8-sig')
queries=[]
for line in src.splitlines():
 m=re.match(r"\s*'([^']+)' = (.*)$",line)
 if m and m.group(2).startswith(('"SELECT',"'SELECT")):
  q=m.group(2)[1:-1]; queries.append((m.group(1),q))
assert len(queries)==5
anchor=ps[119]
anchor=insert_after(anchor,'Ниже приведён SQL-код пяти сохранённых запросов Microsoft Access. Запросы выполняют выборку и не изменяют содержимое таблиц.')
for name,q in queries:
 anchor=insert_after(anchor,'Запрос «'+name+'»:')
 anchor=insert_after(anchor,q)
# Correct descriptions for new reference 5 and retained RFC.
for i in [28,60]:
 p=ps[i]
 for r in p.runs:
  r.text=r.text.replace('описание IDEF0 Национального института стандартов и технологий США','публикация о применении IDEF0').replace('документации NIST','публикации по IDEF0')
p=ps[153]; p.runs[0].text='5. Скворцова Е. И., Ягодкин А. С., Чубунов П. А. Моделирование информационной системы для автомастерской с использованием методологии IDEF0 // Моделирование информационных систем и технологий. 2024. С. 407–415. URL: https://bibl.vgltu.ru/en/nauka/publications/conference_article/6a9c16be32807fdbab8796eb/modeling-an-information-system-for-auto-repair-shop-using-idef0-methodologies/view (дата обращения: 25.12.2026).'
for run in p.runs[1:]:run.text=''
anchor=ps[159]; insert_after(anchor,'12. Shamuratov U. A., Raxmatullayeva A. A., Ochilboyev U. X. Database normalization: optimizing data management // Journal of Universal Science Research. 2024. Vol. 2, № 5. P. 1021–1024. DOI: 10.66301/jusr.v2i5.6116 (дата обращения: 25.12.2026).')
D.save('Курсовая_работа_исправленная.docx')
print('saved',len(queries))
