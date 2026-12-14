import os
os.environ.setdefault('QT_QPA_PLATFORM','offscreen')
from PySide6.QtWidgets import QApplication, QMessageBox
from jira_minutes.ui import MainWindow, Worker, SettingsDialog
from jira_minutes.core import *
from pathlib import Path
app=QApplication.instance() or QApplication([])
ROOT=Path(__file__).resolve().parents[1]

def window(tmp_path):
    w=MainWindow(SettingsRepository(tmp_path/'settings.json')); w.extracted(ApplicationService().extract(ROOT/'samples/sample.docx',defaults())); return w

def test_ui_edit_and_export(tmp_path):
    w=window(tmp_path)
    assert w.table.rowCount()==17 and w.export_button.isEnabled()
    w.table.item(0,0).setText('اصلاح متن')
    assert w.table.item(0,12).text()=='اصلاح متن'
    w.table.cellWidget(0,5).setCurrentText(COMPONENTS[6])
    assert w.session.issues[0].values['Assignee']=='demo.finance'
    w.service.export(w.session,tmp_path/'ui.csv',True); w.close()

def test_worker_and_snapshot(tmp_path):
    worker=Worker(str(ROOT/'samples/sample.docx'),defaults()); got=[]; failed=[]
    worker.completed.connect(got.append); worker.failed.connect(failed.append); worker.start(); worker.wait(); app.processEvents()
    assert len(got)==1 and not failed and len(got[0].issues)==17

def test_add_delete_and_source(tmp_path,monkeypatch):
    w=window(tmp_path); w.table.setCurrentCell(11,0); assert '12-1' in w.source.toPlainText()
    w.add_row(); assert w.table.rowCount()==18 and not w.export_button.isEnabled()
    monkeypatch.setattr(QMessageBox,'question',lambda *a:QMessageBox.Yes)
    w.delete_row(); assert w.table.rowCount()==17 and w.session.deleted==1
    w.session.dirty=False; w.close()

def test_settings_conflict_and_cancel(tmp_path):
    w=window(tmp_path); dialog=SettingsDialog(w.settings,w)
    dialog.users.item(0,1).setText('other.user'); dialog.reject()
    assert w.settings['component_assignees'][COMPONENTS[0]]=='demo.software'
    w.session.dirty=False; w.close()

def test_failed_input_keeps_session(tmp_path,monkeypatch):
    w=window(tmp_path); prior=w.session
    monkeypatch.setattr(QMessageBox,'warning',lambda *args: None)
    w.extract_failed('فایل خراب'); assert w.session is prior and w.table.rowCount()==17
    w.session.dirty=False; w.close()

def test_cancel_export_keeps_dirty(tmp_path,monkeypatch):
    from PySide6.QtWidgets import QFileDialog
    w=window(tmp_path)
    monkeypatch.setattr(QMessageBox,'question',lambda *args:QMessageBox.Yes)
    monkeypatch.setattr(QFileDialog,'getSaveFileName',lambda *args:('',''))
    assert w.export_file() is False and w.session.dirty
    w.session.dirty=False; w.close()
