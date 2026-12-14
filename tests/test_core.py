import copy
import csv
import hashlib
from pathlib import Path
import pytest
from docx import Document
from jira_minutes.core import *
ROOT=Path(__file__).resolve().parents[1]

@pytest.fixture
def sample(): return ApplicationService().extract(ROOT/'samples/sample.docx',defaults())

def test_sample_reference(sample):
    rows=sample.issues
    assert len(rows)==17
    assert all(r.values['Created']=='9/6/2026  12:00:00 AM' for r in rows)
    assert sum(r.values['Status']=='Incomplete' for r in rows)==14
    assert sum(r.values['Status']=='؟' for r in rows)==3
    assert [r.values['بند'] for r in rows]==[str(i) for i in range(1,12)]+['12','12','13','14','14','14']
    expected_users=['demo.infrastructure','demo.infrastructure','demo.finance','demo.web','demo.finance','demo.operations','demo.operations','demo.hr','demo.operations','demo.hr','demo.finance','demo.quality','demo.communications','demo.infrastructure','demo.finance','demo.finance','demo.hr']
    assert [r.values['Assignee'] for r in rows]==expected_users
    expected_dates=['10/4/2026','9/9/2026','9/13/2026','9/13/2026','9/6/2026','9/20/2026','12/21/2026','9/6/2026','9/20/2026','1/3/2027','9/16/2026','9/27/2026','9/9/2026','9/22/2026','11/6/2026','11/6/2026','9/6/2026']
    assert [r.values['Due Date'].split('  ')[0] for r in rows]==expected_dates
    assert not ApplicationService().validate(sample)[0]
    assert rows[11].values['Summary'].startswith('نمونهٔ ساختگی')
    assert rows[12].values['Summary'].startswith('نمونهٔ ساختگی')
    assert '12-1 نمونه' in rows[11].values['Summary']
    assert '12-2 نمونه' in rows[12].values['Summary']
    assert all(r.values['Summary']==r.values['Description'] for r in rows)

def test_csv_roundtrip(sample,tmp_path):
    path=tmp_path/'output.csv'; sample.issues[0].edit('Summary','متن، "نقل قول"\nخط دوم',sample.settings)
    ApplicationService().export(sample,path,True)
    assert path.read_bytes().startswith(b'\xef\xbb\xbf')
    with path.open(encoding='utf-8-sig',newline='') as f:
        reader=csv.DictReader(f); rows=list(reader); assert reader.fieldnames==HEADERS
    assert len(rows)==17 and rows==[r.values for r in sample.issues]
    assert not sample.dirty

@pytest.mark.parametrize('raw',['15/06/1405','۱۵/۰۶/۱۴۰۵','١٥/٠٦/١٤٠٥','1405/06/15'])
def test_date_digits(raw): assert gregorian(raw)=='9/6/2026  12:00:00 AM'
@pytest.mark.parametrize('raw',['31/07/1405','30/12/1405','','31/13/1405','99/01/1405'])
def test_bad_date(raw):
    with pytest.raises(ValueError): gregorian(raw)
def test_leap_date(): assert gregorian('30/12/1399')=='3/20/2021  12:00:00 AM'

def test_split_preserves_source():
    text='مقدمه\nپاراگراف دوم\n۱۲-۱ متن اول\n۱۲-۲ متن دوم'
    assert split_text(text,'12')==['مقدمه\nپاراگراف دوم\n۱۲-۱ متن اول','مقدمه\nپاراگراف دوم\n۱۲-۲ متن دوم']
    assert len(split_text('اشاره به 12-1 و تاریخ 12/01/1405 در جمله','12'))==1

def test_edits(sample):
    issue=sample.issues[4]; issue.edit('Summary','متن جدید',sample.settings); assert issue.values['Description']=='متن جدید'
    issue.edit('Created','9/7/2026  12:00:00 AM',sample.settings); assert issue.values['Due Date']==issue.values['Created']
    issue.edit('Due Date','9/8/2026  12:00:00 AM',sample.settings)
    issue.edit('Created','9/9/2026  12:00:00 AM',sample.settings); assert issue.values['Due Date']=='9/8/2026  12:00:00 AM'
    issue.edit('Status','Routine',sample.settings); assert issue.values['Due Date']=='9/8/2026  12:00:00 AM'
    issue.edit('Component/s',COMPONENTS[0],sample.settings); assert issue.values['Assignee']=='demo.software'

def test_settings(tmp_path,sample):
    s=defaults(); repo=SettingsRepository(tmp_path/'settings.json'); repo.save(s); assert repo.load()==s
    s['component_assignees'][COMPONENTS[0]]='new.user'; repo.save(s)
    assert sample.settings['component_assignees'][COMPONENTS[0]]=='demo.software'
    s['owner_aliases']['مدير زیرساخت']=COMPONENTS[0]
    with pytest.raises(ValueError): repo.save(s)
    repo.path.write_text('{broken',encoding='utf-8')
    with pytest.raises(ValueError): repo.load()
    assert repo.path.read_text()=='{broken'

def test_warning_gate_and_blockers(sample,tmp_path):
    service=ApplicationService()
    with pytest.raises(ValueError): service.export(sample,tmp_path/'a.csv')
    sample.issues[0].edit('Summary','',sample.settings)
    with pytest.raises(ValueError): service.export(sample,tmp_path/'a.csv',True)
    assert not (tmp_path/'a.csv').exists()

def fixture_doc(path,owner='مدیر زیرساخت',due='-',text='متن',number='1'):
    d=Document(); t=d.add_table(rows=1,cols=2); t.cell(0,0).text='زمان برگزاری جلسه'; t.cell(0,1).text='15/06/1405'
    t=d.add_table(rows=1,cols=4)
    for c,x in zip(t.rows[0].cells,['متولی','زمان تعهدی','موضوع','ردیف']): c.text=x
    for c,x in zip(t.add_row().cells,[owner,due,text,number]): c.text=x
    d.save(path); return path

@pytest.mark.parametrize('due',['مستمر','-','—','–','−'])
def test_routine(due,tmp_path):
    session=ApplicationService().extract(fixture_doc(tmp_path/'x.docx',due=due),defaults())
    v=session.issues[0].values; assert v['Status']=='؟' and v['Due Date']==v['Created']
@pytest.mark.parametrize('due',['','به زودی','31/07/1405'])
def test_unresolved(due,tmp_path):
    session=ApplicationService().extract(fixture_doc(tmp_path/'x.docx',due=due),defaults())
    assert ApplicationService().validate(session)[0]
    assert not session.issues[0].values['Due Date']

def test_unknown_owner_and_ambiguity(tmp_path):
    session=ApplicationService().extract(fixture_doc(tmp_path/'x.docx',owner='ناشناخته',due='15/08/1405',text='مقدمه\n1-1 اول\n1-2 دوم'),defaults())
    assert len(session.issues)==2 and ApplicationService().validate(session)[0]
    for issue in session.issues:
        issue.edit('Component/s',COMPONENTS[6],session.settings); issue.edit('Due Date','11/6/2026  12:00:00 AM',session.settings); issue.edit('Status','Incomplete',session.settings)
    assert not ApplicationService().validate(session)[0]

def test_file_unchanged(sample):
    path=ROOT/'samples/sample.docx'; before=hashlib.sha256(path.read_bytes()).digest()
    ApplicationService().extract(path,defaults()); assert hashlib.sha256(path.read_bytes()).digest()==before

def test_bad_document(tmp_path):
    path=tmp_path/'bad.docx'; path.write_bytes(b'bad')
    with pytest.raises(Exception): ApplicationService().extract(path,defaults())
    path=tmp_path/'empty.docx'; Document().save(path)
    with pytest.raises(ValueError): ApplicationService().extract(path,defaults())

def test_atomic_failure_preserves_original(sample,tmp_path,monkeypatch):
    path=tmp_path/'out.csv'; path.write_bytes(b'original')
    def fail(*args): raise PermissionError('locked')
    monkeypatch.setattr(os,'replace',fail)
    with pytest.raises(PermissionError): ApplicationService().export(sample,path,True)
    assert path.read_bytes()==b'original' and sample.dirty
    assert sorted(x.name for x in tmp_path.iterdir())==['out.csv']

def test_repeated_header_and_empty_rows(tmp_path):
    p=fixture_doc(tmp_path/'x.docx'); d=Document(p); t=d.tables[-1]
    for c,x in zip(t.add_row().cells,['متولی','زمان تعهدی','موضوع','ردیف']): c.text=x
    t.add_row()
    for c,x in zip(t.add_row().cells,['مدير زيرساخت','18/06/1405','متن دوم','2']): c.text=x
    d.save(p); session=ApplicationService().extract(p,defaults())
    assert len(session.issues)==2 and session.issues[1].values['Assignee']=='demo.infrastructure'

def test_missing_row_number(tmp_path):
    p=fixture_doc(tmp_path/'x.docx',number='')
    with pytest.raises(ValueError,match='شماره بند'): ApplicationService().extract(p,defaults())

def test_200_resolutions(tmp_path):
    import time
    p=fixture_doc(tmp_path/'x.docx'); d=Document(p); t=d.tables[-1]
    for n in range(2,201):
        for c,x in zip(t.add_row().cells,['مدیر زیرساخت','18/06/1405','مصوبه '+str(n),str(n)]): c.text=x
    d.save(p); start=time.perf_counter(); session=ApplicationService().extract(p,defaults())
    assert len(session.issues)==200 and time.perf_counter()-start<5
