import copy
import csv
import datetime
import json
import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

import jdatetime
from docx import Document

HEADERS = ['Summary','Issue key','Issue Type','Status','Assignee','Component/s','Reporter','منشا','بند','Created','Due Date','label','Description','LINK','موثر در آکورد']
COMPONENTS = ['مدیریت نرم‌افزار','معاونت راهبرد','معاونت منابع انسانی','مدیریت زیرساخت','مدیریت کیفیت','مدیریت ارتباطات','معاونت مالی','مدیریت محصول وب','مدیریت محصول موبایل','مدیریت عملیات']
USERS = ['demo.software','؟','demo.hr','demo.infrastructure','demo.quality','demo.communications','demo.finance','demo.web','demo.mobile','demo.operations']
EDITABLE = {'Summary','Issue key','Status','Assignee','Component/s','بند','Created','Due Date'}
TRANS = str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩يك', '01234567890123456789یک')
def norm(s):
    return re.sub(r'\s+', ' ', s.translate(TRANS).replace('\u200c',' ')).strip()

def defaults():
    aliases = {}
    for c in COMPONENTS:
        aliases[c] = c
        aliases[c.replace('مدیریت','مدیر',1).replace('معاونت','معاون',1)] = c
    for a in ['مدیر بودجه و گزارشات','مدیر بودجه، گزارشات و فروش','مدیر بودجه، فروش و گزارشات']:
        aliases[a] = COMPONENTS[6]
    return {'schema_version':1,'component_assignees':dict(zip(COMPONENTS,USERS)), 'owner_aliases':aliases}

def validate_settings(s):
    if s.get('schema_version') != 1 or set(s.get('component_assignees',{})) != set(COMPONENTS):
        raise ValueError('ساختار تنظیمات معتبر نیست')
    if any(not isinstance(v,str) or not v.strip() for v in s['component_assignees'].values()):
        raise ValueError('نام کاربری نمی‌تواند خالی باشد')
    seen = {}
    for alias,c in s.get('owner_aliases',{}).items():
        if not norm(alias) or c not in COMPONENTS: raise ValueError('عنوان معادل نامعتبر است')
        if norm(alias) in seen and seen[norm(alias)] != c: raise ValueError('عنوان معادل متعارض است: '+alias)
        seen[norm(alias)] = c
    return s

def atomic_write(path, write):
    path = Path(path)
    fd,tmp = tempfile.mkstemp(dir=path.parent, prefix='.'+path.name, suffix='.tmp')
    try:
        with os.fdopen(fd,'w',encoding='utf-8-sig',newline='') as f:
            write(f); f.flush(); os.fsync(f.fileno())
        os.replace(tmp,path)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)

class SettingsRepository:
    def __init__(self,path=None):
        self.path = Path(path) if path else Path(os.environ.get('LOCALAPPDATA',Path.home()/'.local/share'))/'JiraMinutes'/'settings.json'
    def load(self):
        if not self.path.exists(): return defaults()
        return validate_settings(json.loads(self.path.read_text(encoding='utf-8-sig')))
    def save(self,s):
        validate_settings(s); self.path.parent.mkdir(parents=True,exist_ok=True)
        atomic_write(self.path,lambda f:json.dump(s,f,ensure_ascii=False,indent=2))

def gregorian(raw):
    value = norm(raw)
    match = re.fullmatch(r'(\d{1,4})/(\d{1,2})/(\d{1,4})',value)
    if not match: raise ValueError('تاریخ شمسی باید روز/ماه/سال باشد: '+raw)
    a,b,c = map(int,match.groups())
    y,m,d = (a,b,c) if a>1000 else (c,b,a)
    if not 1200<=y<=1600: raise ValueError('سال شمسی نامعتبر')
    date = jdatetime.date(y,m,d).togregorian()
    return f'{date.month}/{date.day}/{date.year}  12:00:00 AM'

def output_date(value):
    if not re.fullmatch(r'\d{1,2}/\d{1,2}/\d{4}  12:00:00 AM',value): raise ValueError('قالب تاریخ میلادی نامعتبر')
    return datetime.datetime.strptime(value,'%m/%d/%Y  %I:%M:%S %p').date()

@dataclass
class Issue:
    values: dict
    source: str = ''
    reference: str = ''
    due_mode: str = 'fixed_date'
    edited: set = field(default_factory=set)
    problems: dict = field(default_factory=dict)
    def edit(self,key,value,settings):
        if key not in EDITABLE: raise ValueError('ستون قابل ویرایش نیست')
        self.values[key]=value; self.edited.add(key); self.problems.pop(key,None)
        if key=='Summary': self.values['Description']=value
        if key=='Component/s':
            self.values['Assignee']=settings['component_assignees'].get(value,'؟')
            self.problems.pop('Assignee',None)
        if key=='Created' and self.due_mode=='follows_created' and 'Due Date' not in self.edited:
            self.values['Due Date']=value
        if key=='Due Date': self.due_mode='fixed_date'

def split_text(text,parent):
    matches = list(re.finditer(r'(?m)^\s*([0-9۰-۹٠-٩]+)\s*[-–−]\s*([0-9۰-۹٠-٩]+)(?=\s|[.:：])',text))
    matches = [m for m in matches if norm(m.group(1))==norm(parent)]
    if not matches: return [text.strip()]
    intro = text[:matches[0].start()].strip()
    return [((intro+'\n') if intro else '')+text[m.start():matches[i+1].start() if i+1<len(matches) else len(text)].strip() for i,m in enumerate(matches)]

def align(raw,n):
    lines=[x.strip() for x in raw.splitlines() if x.strip()]
    if n==1 and len(lines)==1: return lines,False
    if len(lines)==n: return lines,False
    # A single value on a multi-resolution row may be a shared value, but
    # the source does not explicitly assert that. Require manual confirmation.
    return [(lines[i] if i<len(lines) else '') for i in range(n)],True

@dataclass
class Session:
    issues: list
    settings: dict
    dirty: bool = True
    added: int = 0
    deleted: int = 0

class ApplicationService:
    def extract(self,path,settings):
        if Path(path).suffix.lower()!='.docx': raise ValueError('فقط فایل DOCX پشتیبانی می‌شود')
        snapshot=copy.deepcopy(validate_settings(settings))
        doc=Document(path); date=''; found=False; columns=None; issues=[]; last_number=None
        for ti,table in enumerate(doc.tables):
            for ri,row in enumerate(table.rows):
                cells=[c.text for c in row.cells]; normalized=[norm(c) for c in cells]
                if 'زمان برگزاری جلسه' in normalized:
                    idx=normalized.index('زمان برگزاری جلسه')
                    raw=' '.join(cells[idx+1:]).strip(' :：')
                    date=gregorian(raw)
                if all(h in normalized for h in ['موضوع','متولی','زمان تعهدی','ردیف']):
                    columns={h:normalized.index(h) for h in ['موضوع','متولی','زمان تعهدی','ردیف']}; found=True; continue
                if columns is None or not any(normalized): continue
                if len(cells)!=4: columns=None; continue
                parent=norm(cells[columns['ردیف']]); text=cells[columns['موضوع']]
                if not parent.isdigit() and not text.strip(): continue
                if not parent.isdigit(): raise ValueError(f'شماره بند نامعتبر در جدول {ti+1} ردیف {ri+1}')
                if not date: raise ValueError('تاریخ جلسه پیدا نشد')
                texts=split_text(text,parent); owners,ao=align(cells[columns['متولی']],len(texts)); dues,ad=align(cells[columns['زمان تعهدی']],len(texts))
                for k,summary in enumerate(texts):
                    v=dict.fromkeys(HEADERS,''); v.update({'Summary':summary,'Description':summary,'Issue Type':'Task','Reporter':'demo.reporter','بند':parent,'Created':date})
                    issue=Issue(v,text,f'جدول {ti+1}، ردیف {ri+1}، قسمت {k+1}')
                    aliases={norm(a):c for a,c in snapshot['owner_aliases'].items()}
                    comp=aliases.get(norm(owners[k]),'')
                    v['Component/s']=comp; v['Assignee']=snapshot['component_assignees'].get(comp,'؟')
                    if not comp or ao: issue.problems['Component/s']='متولی نیازمند تعیین دستی است: '+owners[k]
                    due=norm(dues[k])
                    if due in ['مستمر','-','–','—','−']:
                        v['Status']='؟'; v['Due Date']=date; issue.due_mode='follows_created'
                    else:
                        try: v['Due Date']=gregorian(dues[k]); v['Status']='Incomplete'
                        except ValueError: issue.problems['Due Date']='موعد خالی یا نامعتبر: '+dues[k]; issue.due_mode='unresolved'
                    if ad: issue.problems['Due Date']='تطبیق موعد مبهم است؛ مقدار را تأیید یا اصلاح کنید'
                    if last_number is not None and k==0 and int(parent)!=last_number+1:
                        issue.problems['_warning']='شماره بند تکراری یا غیرمتوالی است'
                    issues.append(issue)
                last_number=int(parent)
        if not found or not issues: raise ValueError('جدول مصوبات پیدا نشد')
        return Session(issues,snapshot)
    def validate(self,session):
        errors=[]; warnings=[]
        if not session.issues: errors.append('جدول مصوبات خالی است')
        for i,issue in enumerate(session.issues,1):
            v=issue.values; prefix=f'ردیف {i}: '
            for key,message in issue.problems.items():
                (warnings if key=='_warning' else errors).append(prefix+message)
            for key in ['Summary','بند','Created','Due Date','Component/s','Assignee','Status']:
                if not v[key].strip(): errors.append(prefix+key+' خالی است')
            if v['Component/s'] not in COMPONENTS: errors.append(prefix+'Component نامعتبر')
            if v['Status'] not in ['Incomplete','Routine','Executive Order','؟']: errors.append(prefix+'Status نامعتبر')
            for key in ['Created','Due Date']:
                try: output_date(v[key])
                except ValueError: errors.append(prefix+key+' نامعتبر است')
            try:
                if output_date(v['Due Date'])<output_date(v['Created']): warnings.append(prefix+'موعد قبل از جلسه است')
            except ValueError: pass
            if v['Status']=='؟' or v['Assignee']=='؟': warnings.append(prefix+'علامت سؤال نیازمند تکمیل دستی است')
            if v['Description']!=v['Summary'] or v['Issue Type']!='Task' or v['Reporter']!='demo.reporter': errors.append(prefix+'مقادیر ثابت ناسازگار')
            if any(v[k] for k in ['منشا','label','LINK','موثر در آکورد']): errors.append(prefix+'ستون ثابت باید خالی باشد')
        return errors,warnings
    def export(self,session,path,allow_warnings=False):
        errors,warnings=self.validate(session)
        if errors: raise ValueError('\n'.join(errors))
        if warnings and not allow_warnings: raise ValueError('هشدارها باید تأیید شوند')
        def write(f):
            writer=csv.DictWriter(f,fieldnames=HEADERS,lineterminator='\r\n'); writer.writeheader()
            for issue in session.issues: writer.writerow(issue.values)
        atomic_write(path,write); session.dirty=False
