from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Cm
from docx.shape import InlineShape
from docx.text.paragraph import Paragraph
from copy import deepcopy
import re
f='Курсовая_работа_исправленная.docx';d=Document(f); p=d.paragraphs
# Start each chapter on its own page, without changing its typography.
p[55].paragraph_format.page_break_before=True
# Align the narrative with the actual three functional blocks in figure 2.
def replace_all(p,s):
 p.runs[0].text=s
 for r in p.runs[1:]:r.text=''
replace_all(p[59],'На первом уровне выделены три функции: A1 «Упорядочить справочные сведения», A2 «Учесть подключения и платежи» и A3 «Подготовить сведения и выборки». A1 упорядочивает данные об организациях, сотрудниках, оборудовании и IP-адресах. A2 использует справочные сведения при учёте подключений и платежей. A3 получает данные учёта и формирует упорядоченные сведения и выборки.')
replace_all(p[61],p[61].text.replace('A1–A4','A1–A3'))
# Preserve every image in the figure, but show three enlarged portions of the physical schema.
image_p=p[74]; caption=p[75]
image_p.paragraph_format.page_break_before=True
image_p.paragraph_format.keep_with_next=True
caption.paragraph_format.keep_with_next=False
orig_image=deepcopy(image_p._p);orig_caption=deepcopy(caption._p)
def crop_panel(el,idx):
 sh=InlineShape(el.xpath('.//wp:inline')[0]);bf=sh._inline.graphic.graphicData.pic.blipFill
 existing=bf.xpath('./a:srcRect')
 if existing: rect=existing[0]
 else: rect=OxmlElement('a:srcRect');bf.insert(1,rect)
 rect.set('l',str([0,33333,66667][idx]));rect.set('r',str([66667,33333,0][idx]));rect.set('b','16000')
 sh.width=Cm(12.1);sh.height=Cm(19.73)
 pr=Paragraph(el,image_p._parent);pr.paragraph_format.page_break_before=True;pr.paragraph_format.keep_with_next=True
 return pr
crop_panel(image_p._p,0)
replace_all(caption,'Рисунок 3 – Физическая модель базы данных DataCenter (лист 1 из 3)')
anchor=caption._p
for idx in (1,2):
 newimage=deepcopy(orig_image);anchor.addnext(newimage);crop_panel(newimage,idx)
 newcap=deepcopy(orig_caption);newimage.addnext(newcap);cp=Paragraph(newcap,caption._parent);replace_all(cp,'Рисунок 3 – Физическая модель базы данных DataCenter (лист '+str(idx+1)+' из 3)');cp.paragraph_format.keep_with_next=False;anchor=newcap
replace_all(p[73],'Физическая структура таблиц и типы полей базы данных представлены на рисунке 3 в трёх частях; связи между таблицами приведены в подразделе 2.3.')
# Sort sources by the categories required by the methodology and adjust all references.
order=[11,2,1,6,3,7,8,9,10,4,5,12];mapping={old:new for new,old in enumerate(order,1)}
def rewrite_cites(par):
 runs=par.runs; text=''.join(r.text for r in runs)
 matches=list(re.finditer(r'\[([\d,–\- ]+)\]',text))
 for m in reversed(matches):
  vals=[]
  for part in m.group(1).split(','):
   part=part.strip();rr=re.fullmatch(r'(\d+)\s*[–-]\s*(\d+)',part)
   if rr:vals.extend(range(int(rr.group(1)),int(rr.group(2))+1))
   else: vals.append(int(part))
  value='['+', '.join(str(mapping[x]) for x in vals)+']'
  offset=0;loc=[]
  for r in runs:
   end=offset+len(r.text)
   if end>m.start() and offset<m.end():loc.append((r,max(0,m.start()-offset),min(len(r.text),m.end()-offset)))
   offset=end
  if loc:
   for j,(r,a,b) in enumerate(loc):r.text=r.text[:a]+(value if j==0 else '')+r.text[b:]
for para in d.paragraphs:
 if para not in p[165:177]:rewrite_cites(para)
refs={i+1:p[165+i] for i in range(12)}
for old in order:
 par=refs[old]; first=par.runs[0];first.text=re.sub(r'^\d+\s+\d+\.\s*|^\d+\.\s*',str(mapping[old])+'. ',first.text,count=1)
# Move in order after the bibliography heading, preserving run styles.
anchor=p[164]._p
for old in order:
 el=refs[old]._p;anchor.addnext(el);anchor=el
Dout='Курсовая_работа_исправленная.docx';d.save(Dout)
print('saved')
