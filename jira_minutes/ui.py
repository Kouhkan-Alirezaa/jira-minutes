import copy
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QApplication,QMainWindow,QWidget,QVBoxLayout,QHBoxLayout,QPushButton,QLabel,QTableWidget,QTableWidgetItem,QTextEdit,QSplitter,QFileDialog,QMessageBox,QDialog,QDialogButtonBox,QComboBox,QAbstractItemView,QHeaderView)
from .core import *

class Worker(QThread):
    completed=Signal(object)
    failed=Signal(str)
    def __init__(self,path,settings,parent=None):
        super().__init__(parent); self.path=path; self.settings=copy.deepcopy(settings)
    def run(self):
        try: self.completed.emit(ApplicationService().extract(self.path,self.settings))
        except Exception as exc: self.failed.emit('خواندن فایل ناموفق بود: '+str(exc))

class SettingsDialog(QDialog):
    def __init__(self,settings,parent=None):
        super().__init__(parent); self.setWindowTitle('تنظیمات نگاشت'); self.resize(850,600)
        self.settings=copy.deepcopy(settings)
        layout=QVBoxLayout(self); layout.addWidget(QLabel('تغییرات فقط روی پردازش بعدی اعمال می‌شوند.'))
        self.users=QTableWidget(len(COMPONENTS),2); self.users.setHorizontalHeaderLabels(['Component','Assignee'])
        for i,c in enumerate(COMPONENTS):
            item=QTableWidgetItem(c); item.setFlags(item.flags() & ~Qt.ItemIsEditable); self.users.setItem(i,0,item)
            self.users.setItem(i,1,QTableWidgetItem(settings['component_assignees'][c]))
        self.users.horizontalHeader().setSectionResizeMode(0,QHeaderView.Stretch); layout.addWidget(self.users)
        layout.addWidget(QLabel('عنوان‌های معادل متولی (هر عنوان فقط یک Component)'))
        self.aliases=QTableWidget(0,2); self.aliases.setHorizontalHeaderLabels(['عنوان متولی در Word','Component'])
        for a,c in settings['owner_aliases'].items(): self.add_alias(a,c)
        self.aliases.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch); layout.addWidget(self.aliases)
        buttons=QHBoxLayout()
        for text,callback in [('افزودن عنوان',lambda:self.add_alias()),('حذف عنوان',self.remove_alias)]:
            b=QPushButton(text); b.clicked.connect(callback); buttons.addWidget(b)
        layout.addLayout(buttons)
        box=QDialogButtonBox(QDialogButtonBox.Save|QDialogButtonBox.Cancel); box.accepted.connect(self.accept_valid); box.rejected.connect(self.reject); layout.addWidget(box)
    def add_alias(self,a='',c=None):
        i=self.aliases.rowCount(); self.aliases.insertRow(i); self.aliases.setItem(i,0,QTableWidgetItem(a))
        combo=QComboBox(); combo.addItems(COMPONENTS); combo.setCurrentText(c or COMPONENTS[0]); self.aliases.setCellWidget(i,1,combo)
    def remove_alias(self):
        if self.aliases.currentRow()>=0: self.aliases.removeRow(self.aliases.currentRow())
    def accept_valid(self):
        try:
            aliases={}; seen={}
            for i in range(self.aliases.rowCount()):
                a=self.aliases.item(i,0).text().strip(); c=self.aliases.cellWidget(i,1).currentText()
                if norm(a) in seen and seen[norm(a)]!=c: raise ValueError('عنوان معادل متعارض است: '+a)
                if not a: raise ValueError('عنوان معادل خالی است')
                seen[norm(a)]=c; aliases[a]=c
            self.settings={'schema_version':1,'component_assignees':{c:self.users.item(i,1).text().strip() for i,c in enumerate(COMPONENTS)},'owner_aliases':aliases}
            validate_settings(self.settings); self.accept()
        except Exception as exc: QMessageBox.warning(self,'تنظیمات نامعتبر',str(exc))

class MainWindow(QMainWindow):
    def __init__(self,repository=None):
        super().__init__(); self.setWindowTitle('صورتجلسه به جیرا | Jira Minutes'); self.resize(1280,820)
        self.setLayoutDirection(Qt.RightToLeft); self.repo=repository or SettingsRepository(); self.service=ApplicationService(); self.session=None; self.worker=None; self.loading=False; self.settings_error=None
        try: self.settings=self.repo.load()
        except Exception as exc: self.settings=defaults(); self.settings_error=str(exc)
        main=QWidget(); self.setCentralWidget(main); layout=QVBoxLayout(main)
        title=QLabel('تبدیل صورتجلسه Word به CSV جیرا'); title.setStyleSheet('font-size:22px;font-weight:bold;padding:12px'); layout.addWidget(title)
        bar=QHBoxLayout(); self.open_button=QPushButton('انتخاب صورتجلسه'); self.open_button.clicked.connect(self.open_file); bar.addWidget(self.open_button)
        for text,callback in [('تنظیمات نگاشت',self.configure),('افزودن مصوبه',self.add_row),('حذف مصوبه',self.delete_row)]:
            b=QPushButton(text); b.clicked.connect(callback); bar.addWidget(b)
        self.export_button=QPushButton('ذخیره CSV'); self.export_button.clicked.connect(self.export_file); bar.addWidget(self.export_button); layout.addLayout(bar)
        self.count=QLabel('فایل Word با قالب ثابت را انتخاب کنید.'); layout.addWidget(self.count)
        splitter=QSplitter(Qt.Vertical); layout.addWidget(splitter)
        self.table=QTableWidget(0,len(HEADERS)); self.table.setHorizontalHeaderLabels(HEADERS); self.table.setSelectionBehavior(QAbstractItemView.SelectRows); self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setAlternatingRowColors(True); self.table.setWordWrap(False); self.table.setColumnWidth(0,410); self.table.setColumnWidth(5,260)
        self.table.itemChanged.connect(self.item_changed); self.table.currentCellChanged.connect(self.show_source); splitter.addWidget(self.table)
        detail=QSplitter(Qt.Horizontal); self.source=QTextEdit(); self.source.setReadOnly(True); self.source.setPlaceholderText('متن اصلی مصوبه و محل منبع'); detail.addWidget(self.source)
        self.messages=QTextEdit(); self.messages.setReadOnly(True); self.messages.setPlaceholderText('نتیجه اعتبارسنجی'); detail.addWidget(self.messages); splitter.addWidget(detail); splitter.setSizes([500,180])
        self.statusBar().showMessage('آفلاین • بدون ذخیره سابقه • خروجی فقط CSV')
        self.setStyleSheet('QPushButton{padding:9px;border:1px solid #bbb;border-radius:5px} QTableWidget{font-size:13px} QLabel{padding:4px}')
        if self.settings_error:
            self.messages.setPlainText('تنظیمات خراب است؛ فعلاً پیش‌فرض استفاده می‌شود. برای بازنشانی آگاهانه، تنظیمات را باز کرده و ذخیره کنید.\n'+self.settings_error)
    def confirm_dirty(self):
        if not self.session or not self.session.dirty: return True
        box=QMessageBox(self); box.setWindowTitle('تغییرات صادرنشده'); box.setText('مصوبات هنوز با آخرین تغییرات صادر نشده‌اند.')
        save=box.addButton('ذخیره CSV',QMessageBox.AcceptRole); discard=box.addButton('کنار گذاشتن',QMessageBox.DestructiveRole); box.addButton('بازگشت',QMessageBox.RejectRole); box.exec()
        if box.clickedButton()==save: return self.export_file()
        return box.clickedButton()==discard
    def open_file(self):
        if self.worker and self.worker.isRunning(): return
        path,_=QFileDialog.getOpenFileName(self,'انتخاب صورتجلسه','','Word (*.docx)')
        if not path: return
        if not self.confirm_dirty(): return
        self.open_button.setEnabled(False); self.table.setEnabled(False); self.export_button.setEnabled(False)
        self.worker=Worker(path,self.settings,self); self.worker.completed.connect(self.extracted); self.worker.failed.connect(self.extract_failed); self.worker.finished.connect(self.finished); self.worker.start()
        self.statusBar().showMessage('در حال خواندن صورتجلسه…')
    def finished(self):
        self.open_button.setEnabled(True); self.table.setEnabled(True); self.refresh_validation()
        self.statusBar().showMessage('آماده')
    def extracted(self,session): self.session=session; self.render()
    def extract_failed(self,message): QMessageBox.warning(self,'خطای ورودی',message)
    def render(self):
        self.loading=True; self.table.blockSignals(True); self.table.setRowCount(0)
        if self.session:
            self.table.setRowCount(len(self.session.issues))
            for r,issue in enumerate(self.session.issues):
                for c,key in enumerate(HEADERS):
                    item=QTableWidgetItem(issue.values[key]); item.setToolTip(issue.values[key]); self.table.setItem(r,c,item)
                    if key not in EDITABLE: item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                    if key in ['Status','Component/s']:
                        combo=QComboBox(); combo.addItems(['؟','Incomplete','Routine','Executive Order'] if key=='Status' else ['']+COMPONENTS); combo.setCurrentText(issue.values[key]); self.table.setCellWidget(r,c,combo)
                        combo.currentTextChanged.connect(lambda value,r=r,key=key:self.combo_changed(r,key,value))
        self.table.blockSignals(False); self.loading=False; self.refresh_validation()
        if self.table.rowCount(): self.table.setCurrentCell(0,0)
    def change(self,r,key,value):
        if self.loading or not self.session: return
        issue=self.session.issues[r]
        if key=='Component/s' and 'Assignee' in issue.edited:
            if QMessageBox.question(self,'تغییر مسئول','مسئول دستی با مقدار نگاشت جایگزین شود؟')!=QMessageBox.Yes: self.render(); return
        issue.edit(key,value,self.session.settings); self.session.dirty=True
        self.table.blockSignals(True)
        for k in ['Description','Assignee','Due Date']:
            self.table.item(r,HEADERS.index(k)).setText(issue.values[k])
        self.table.blockSignals(False); self.refresh_validation(); self.show_source()
    def item_changed(self,item): self.change(item.row(),HEADERS[item.column()],item.text())
    def combo_changed(self,r,key,value):
        self.table.blockSignals(True); self.table.item(r,HEADERS.index(key)).setText(value); self.table.blockSignals(False); self.change(r,key,value)
    def show_source(self,*args):
        if self.session and 0<=self.table.currentRow()<len(self.session.issues):
            issue=self.session.issues[self.table.currentRow()]; self.source.setPlainText(issue.reference+'\n\n'+issue.source)
    def refresh_validation(self):
        if not self.session: self.export_button.setEnabled(False); return
        errors,warnings=self.service.validate(self.session)
        self.count.setText(f'{len(self.session.issues)} مصوبه | {len(errors)} خطا | {len(warnings)} هشدار | افزوده: {self.session.added} | حذف‌شده: {self.session.deleted}')
        self.messages.setPlainText('\n'.join(['خطا: '+x for x in errors]+['هشدار: '+x for x in warnings]) or 'آماده خروجی')
        self.export_button.setEnabled(not errors and not (self.worker and self.worker.isRunning()))
        self.table.blockSignals(True)
        for r,issue in enumerate(self.session.issues):
            for c,key in enumerate(HEADERS):
                self.table.item(r,c).setBackground(QColor('#fff2bf') if issue.values[key]=='؟' else QColor('#ffe0e0') if key in issue.problems else QColor('white'))
                widget=self.table.cellWidget(r,c)
                if widget: widget.setStyleSheet('background:#ffe0e0' if key in issue.problems else 'background:#fff2bf' if issue.values[key]=='؟' else '')
        self.table.blockSignals(False)
    def add_row(self):
        if not self.session or (self.worker and self.worker.isRunning()): return
        v=dict.fromkeys(HEADERS,''); v.update({'Issue Type':'Task','Reporter':'demo.reporter','Status':'؟','Assignee':'؟','Created':self.session.issues[0].values['Created'] if self.session.issues else ''})
        self.session.issues.append(Issue(v,reference='افزوده‌شده توسط کاربر')); self.session.added+=1; self.session.dirty=True; self.render(); self.table.setCurrentCell(len(self.session.issues)-1,0)
    def delete_row(self):
        r=self.table.currentRow()
        if not self.session or r<0 or (self.worker and self.worker.isRunning()): return
        if QMessageBox.question(self,'حذف مصوبه','مصوبه انتخاب‌شده حذف شود؟')==QMessageBox.Yes:
            del self.session.issues[r]; self.session.deleted+=1; self.session.dirty=True; self.render()
    def configure(self):
        dialog=SettingsDialog(self.settings,self)
        if dialog.exec()==QDialog.Accepted:
            if self.settings_error and QMessageBox.question(self,'بازنشانی تنظیمات','فایل تنظیمات خراب با تنظیمات جدید جایگزین شود؟')!=QMessageBox.Yes: return
            try: self.repo.save(dialog.settings); self.settings=dialog.settings; self.settings_error=None
            except Exception as exc: QMessageBox.warning(self,'خطای ذخیره تنظیمات',str(exc))
    def export_file(self):
        if not self.session: return False
        errors,warnings=self.service.validate(self.session)
        if errors: QMessageBox.warning(self,'نیازمند اصلاح','\n'.join(errors)); return False
        if warnings and QMessageBox.question(self,'بازبینی هشدارها','\n'.join(warnings)+'\n\nبا حفظ این موارد خروجی ذخیره شود؟')!=QMessageBox.Yes: return False
        path,_=QFileDialog.getSaveFileName(self,'ذخیره خروجی','jira_minutes.csv','CSV (*.csv)')
        if not path: return False
        if not path.lower().endswith('.csv'):
            path+='.csv'
            if Path(path).exists() and QMessageBox.question(self,'جایگزینی خروجی','فایل موجود جایگزین شود؟')!=QMessageBox.Yes: return False
        try:
            self.service.export(self.session,path,allow_warnings=True); self.statusBar().showMessage('خروجی ذخیره شد: '+path); return True
        except Exception as exc: QMessageBox.warning(self,'خطای ذخیره CSV',str(exc)); return False
    def closeEvent(self,event):
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self,'در حال پردازش','لطفاً تا پایان پردازش صبر کنید.'); event.ignore(); return
        if self.confirm_dirty(): event.accept()
        else: event.ignore()

def main():
    app=QApplication([]); app.setApplicationName('JiraMinutes'); app.setLayoutDirection(Qt.RightToLeft)
    window=MainWindow(); window.show(); return app.exec()
