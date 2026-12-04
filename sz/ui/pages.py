"""Страницы: новая СЗ, реестр, просмотр СЗ, статистика, справочники."""
import datetime
import json
import os
import tempfile
from queue import Empty, SimpleQueue
from threading import Thread

from PyQt5.QtCore import QDate, Qt, QTimer, pyqtSignal
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (QAbstractItemView, QComboBox, QDateEdit, QFormLayout,
                             QGridLayout, QHBoxLayout, QHeaderView, QLineEdit, QListWidget,
                             QListWidgetItem, QPlainTextEdit, QScrollArea, QSplitter,
                             QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
                             QDialog, QTextBrowser, QFrame, QFileDialog, QCheckBox)

from .. import actions, docx, scans, templates, word_print
from ..store import DEFAULT_NUMBER_PREFIX, DEFAULT_OUTPUT_DIR
from .common import (BarList, ColumnChart, SheetView, button, esc, hbox, label, panel,
                     sheet_frame, show_in_folder, open_file)
from .editor import FormattedTextEdit
from .templates import TemplatesTab, TemplateFieldsDialog

MONTHS = ['янв', 'фев', 'мар', 'апр', 'май', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек']
MONTHS_FULL = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь', 'Июль', 'Август',
               'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
MONTHS_IN = ['январе', 'феврале', 'марте', 'апреле', 'мае', 'июне', 'июле', 'августе',
             'сентябре', 'октябре', 'ноябре', 'декабре']


class Page(QWidget):
    def __init__(self, win):
        super().__init__()
        self.win = win

    @property
    def store(self):
        return self.win.store

    def reload(self):
        """Перечитывает данные из базы и обновляет страницу."""

    def on_external_change(self):
        """Базу изменил другой пользователь."""
        self.reload()


def page_layout(widget, title=None):
    lay = QVBoxLayout(widget)
    lay.setContentsMargins(24, 18, 24, 18)
    lay.setSpacing(12)
    if title:
        lay.addWidget(label(title, 'title'))
    return lay


def field_label(text, optional=False):
    return label(text + (' <span style="color:#6b7385;font-weight:normal">необязательно</span>'
                         if optional else ''), 'fieldLabel')


def fill_combo(combo, rows, text, placeholder):
    """Заполняет список, сохраняя выбранное значение."""
    current = combo.currentData()
    combo.blockSignals(True)
    combo.clear()
    combo.addItem(placeholder, None)
    for r in rows:
        combo.addItem(text(r), r['id'])
    index = combo.findData(current) if current is not None else 0
    combo.setCurrentIndex(max(0, index))
    combo.blockSignals(False)


def read_only_table(headers):
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setSelectionMode(QAbstractItemView.SingleSelection)
    t.verticalHeader().setVisible(False)
    t.setWordWrap(True)
    t.setAlternatingRowColors(False)
    t.setShowGrid(False)
    t.verticalHeader().setDefaultSectionSize(32)
    return t


def cell(text, data=None):
    item = QTableWidgetItem(str(text if text is not None else ''))
    if data is not None:
        item.setData(Qt.UserRole, data)
    return item


def scrolled(widget, horizontal=False):
    area = QScrollArea()
    area.setWidgetResizable(True)
    if not horizontal:
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    widget.setObjectName('scrollBody')
    area.setWidget(widget)
    return area


# ---------- Новая СЗ ----------

class DateEditWithoutWheel(QDateEdit):
    def wheelEvent(self, event):
        # Передаём прокрутку родительской форме.
        event.ignore()


class NewMemoPage(Page):
    def __init__(self, win):
        super().__init__(win)
        self.edit_snapshot = None
        self.topics = []
        self.addressees = []
        self.employees = []
        self.signer = None
        self.chosen = []  # id адресатов в порядке выбора
        self.next_numbers = {}  # год -> следующий номер, чтобы не читать базу на каждое нажатие

        form = QWidget()
        lay = page_layout(form)
        self.form_title = label('Новая служебная записка', 'title')
        lay.addWidget(self.form_title)
        self.warn = label('', 'warn', wrap=True)
        self.warn.linkActivated.connect(self.win.open_link)
        lay.addWidget(self.warn)

        lay.addWidget(field_label('Тематика работ'))
        self.topic = QComboBox()
        lay.addWidget(self.topic)
        self.configuration_control = QCheckBox('Для конфигурационного контроля')
        lay.addWidget(self.configuration_control)

        lay.addWidget(field_label('Кому'))
        self.addr_filter = QLineEdit()
        self.addr_filter.setPlaceholderText('Найти отдел или фамилию')
        self.addr_filter.setClearButtonEnabled(True)
        self.addr_filter.textChanged.connect(self.filter_addressees)
        lay.addWidget(self.addr_filter)
        self.addr_list = QListWidget()
        self.addr_list.setMinimumHeight(140)
        self.addr_list.itemChanged.connect(self.addressee_toggled)
        lay.addWidget(self.addr_list)
        lay.addWidget(label('Можно выбрать несколько. В записке адресаты идут в порядке выбора.', 'hint', wrap=True))

        lay.addWidget(field_label('Дата'))
        self.date = DateEditWithoutWheel(QDate.currentDate())
        self.date.setCalendarPopup(True)
        self.date.setDisplayFormat('dd.MM.yyyy')
        self.date.setMaximumWidth(160)
        lay.addWidget(self.date)

        lay.addWidget(field_label('Текст'))
        self.template_picker = QComboBox()
        self.template_picker.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.template_picker.setAccessibleName('Шаблон СЗ или формулировка')
        self.template_insert = button('Вставить', on_click=self.insert_template)
        self.template_manage = button('Шаблоны…', 'link', lambda: self.win.navigate('dirs', 'templates'))
        lay.addWidget(self.template_picker)
        lay.addWidget(hbox(self.template_insert, self.template_manage))
        lay.addWidget(label('Полная СЗ заменяет текст; формулировка вставляется в позицию курсора.',
                            'hint', wrap=True))
        self.template_picker.currentIndexChanged.connect(
            lambda: self.template_insert.setEnabled(self.template_picker.currentData() is not None))
        self.body = FormattedTextEdit('Каждый абзац с новой строки')
        self.body.setMinimumHeight(220)
        lay.addWidget(self.body)

        lay.addWidget(field_label('Приложение', optional=True))
        self.attachment = QPlainTextEdit()
        self.attachment.setPlaceholderText('Например: смета на 2 л. в 1 экз.')
        self.attachment.setFixedHeight(60)
        lay.addWidget(self.attachment)

        lay.addWidget(field_label('Подписант'))
        self.signer_label = label('', wrap=True)
        self.signer_change = button('Изменить', 'link', lambda: self.win.navigate('dirs', 'employees'))
        lay.addWidget(hbox(self.signer_label, self.signer_change))

        lay.addWidget(field_label('Исполнитель'))
        self.executor_filter = QLineEdit()
        self.executor_filter.setPlaceholderText('Найти сотрудника по ФИО или телефону')
        self.executor_filter.setClearButtonEnabled(True)
        self.executor_filter.textChanged.connect(self.filter_executors)
        lay.addWidget(self.executor_filter)
        self.executor = QComboBox()
        lay.addWidget(self.executor)
        self.executor_empty = label('Сотрудники не найдены. Измените или очистите поиск.', 'hint', wrap=True)
        self.executor_empty.hide()
        lay.addWidget(self.executor_empty)

        self.submit = button('Создать и сформировать Word', 'primary', self.create)
        self.clear_btn = button('Очистить', on_click=self.clear_form)
        self.cancel_edit_btn = button('Отмена', on_click=self.cancel_edit)
        self.cancel_edit_btn.hide()
        self.reload_saved_btn = button('Перечитать СЗ', on_click=self.reload_saved)
        self.reload_saved_btn.hide()
        self.previous_draft_btn = button('Показать мой предыдущий текст', on_click=self.show_previous_draft)
        self.previous_draft_btn.hide()
        self.number_note = label('', 'hint', wrap=True)
        lay.addSpacing(6)
        lay.addWidget(hbox(self.submit, self.clear_btn, self.cancel_edit_btn))
        lay.addWidget(hbox(self.reload_saved_btn, self.previous_draft_btn))
        lay.addWidget(self.number_note)
        lay.addStretch(1)

        self.sheet = SheetView()
        splitter = QSplitter(Qt.Horizontal)
        splitter.addWidget(scrolled(form, horizontal=True))
        splitter.addWidget(sheet_frame(self.sheet))
        splitter.setStretchFactor(0, 5)
        splitter.setStretchFactor(1, 6)
        splitter.setSizes([520, 620])
        splitter.setChildrenCollapsible(False)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(splitter)

        for signal in (self.topic.currentIndexChanged, self.configuration_control.toggled,
                       self.executor.currentIndexChanged,
                       self.date.dateChanged, self.body.changed, self.attachment.textChanged):
            signal.connect(self.update_preview)
        self.topic.currentIndexChanged.connect(self.reload_template_picker)
        self.configuration_control.clicked.connect(self.insert_configuration_control_template)

    def reload_template_picker(self):
        if not self.store:
            return
        topic_id = self.topic.currentData()
        if topic_id == -1 and self.edit_snapshot:
            topic_id = self.edit_snapshot['memo']['topic_id']
        rows = templates.list_templates(self.store, active_only=True, topic_id=topic_id)
        fill_combo(self.template_picker, rows,
                   lambda row: row['name'] + ' — ' + templates.KINDS[row['kind']],
                   'Выберите шаблон или формулировку' if rows else 'Нет шаблонов — добавьте в справочнике')
        self.template_insert.setEnabled(self.template_picker.currentData() is not None)

    def insert_configuration_control_template(self, checked):
        if checked and self.store:
            ok, row = self.win.act(lambda: templates.configuration_control_template(self.store))
            if ok and row:
                self.apply_template(row)

    def insert_template(self):
        row_id = self.template_picker.currentData()
        if row_id is None:
            return
        ok, row = self.win.act(lambda: templates.get_template(self.store, row_id))
        if not ok:
            self.reload_template_picker()
            return
        if not row['active']:
            self.win.flash('Шаблон отключён. Выберите другой шаблон.', 'error')
            self.reload_template_picker()
            return
        self.apply_template(row)

    def apply_template(self, row):
        content = templates.paragraphs(row)
        attachment = templates.attachment_paragraphs(row.get('attachment'))
        field_content = content + attachment
        names = templates.fields(field_content)
        topic = next((r for r in self.topics if r['id'] == self.topic.currentData()), {})
        if not topic and row['topic_id']:
            topic = next((r for r in self.topics if r['id'] == row['topic_id']), {})
        executor = next((r for r in self.employees if r['id'] == self.executor.currentData()), {})
        defaults = {'дата': self.date.date().toString('dd.MM.yyyy'),
                    'исполнитель': executor.get('full_name', ''), 'тематика': topic.get('name', '')}
        values = {}
        if names:
            options = templates.field_options(row, field_content)
            dialog = TemplateFieldsDialog(names, defaults, self, options=options)
            if dialog.exec_() != QDialog.Accepted:
                return
            values = dialog.values()
        replace = row['kind'] == 'memo'
        if replace and self.body.plain_text().strip() and not self.win.confirm(
                'Заменить весь текст СЗ шаблоном «%s»? Вставку можно отменить сочетанием Ctrl+Z.' % row['name']):
            return
        ok, rendered = self.win.act(lambda: (templates.render(content, values),
                                             docx.rich_plain_text(templates.render(attachment, values))))
        if ok:
            body, attachment_text = rendered
            if self.topic.currentData() is None and row['topic_id']:
                index = self.topic.findData(row['topic_id'])
                if index >= 0:
                    self.topic.setCurrentIndex(index)
            self.body.insert_paragraphs(body, replace=replace)
            if attachment_text:
                self.attachment.appendPlainText(attachment_text)

    def reload(self):
        s = self.store
        self.topics = s.all('SELECT * FROM topics ORDER BY name')
        self.addressees = s.all('SELECT * FROM addressees ORDER BY department, head_name')
        self.employees = s.all('SELECT * FROM employees ORDER BY full_name')
        self.signer = s.signer
        self.next_numbers = {}
        self.prefix, self.org_name, self.city = s.number_prefix, s.org_name, s.city
        if self.edit_snapshot:
            m = self.edit_snapshot['memo']
            self.topics.insert(0, {'id': -1, 'name': m['topic_name'], '_saved': True})
            self.employees.insert(0, {'id': -1, 'full_name': m['executor_name'],
                                      'phone': m['executor_phone'], '_saved': True})
            self.addressees = [dict(a, id=-i-1, _saved=True)
                               for i, a in enumerate(self.edit_snapshot['addressees'])] + self.addressees
            self.signer = {'id': m['signer_id'], 'full_name': m['signer_name'], 'position': m['signer_position']}
            self.org_name = m['org_name'] if m['org_name'] is not None else s.org_name
            self.city = m['city']
        fill_combo(self.topic, self.topics, lambda t: t['name'] + (' (из СЗ)' if t.get('_saved') else ''),
                   'Выберите тематику')
        fill_combo(self.executor, self.employees,
                   lambda e: e['full_name'] + (', ' + e['phone'] if e['phone'] else '')
                   + (' (из СЗ)' if e.get('_saved') else ''),
                   'Выберите сотрудника')
        self.filter_executors()
        ids = {a['id'] for a in self.addressees}
        self.chosen = [i for i in self.chosen if i in ids]
        self.addr_list.blockSignals(True)
        self.addr_list.clear()
        for a in self.addressees:
            item = QListWidgetItem()
            item.setData(Qt.UserRole, a['id'])
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if a['id'] in self.chosen else Qt.Unchecked)
            self.addr_list.addItem(item)
        self.addr_list.blockSignals(False)
        self.addr_filter.setVisible(len(self.addressees) > 6)
        self.update_picker()
        self.filter_addressees()

        missing = []
        if not self.topics:
            missing.append('<a href="dirs:topics">тематики работ</a>')
        if not self.addressees:
            missing.append('<a href="dirs:addressees">адресатов</a>')
        if not self.employees:
            missing.append('<a href="dirs:employees">сотрудников</a>')
        warnings = []
        if missing:
            warnings.append('Чтобы создать записку, добавьте в справочники %s.' % ', '.join(missing))
        if self.employees and not self.signer:
            warnings.append('Подписант не назначен. Отметьте его галочкой в справочнике '
                            '<a href="dirs:employees">«Сотрудники»</a>.')
        self.warn.setText('<br>'.join(warnings))
        self.warn.setVisible(bool(warnings))

        if self.signer:
            self.signer_label.setText('%s<br><span style="color:#6b7385">%s</span>' % (
                esc(docx.short_name(self.signer['full_name'])),
                esc(self.signer['position'] or 'должность не указана').replace('\n', '<br>')))
        else:
            self.signer_label.setText('<span style="color:#6b7385">не назначен</span>')
        self.update_preview()
        self.reload_template_picker()

    def on_external_change(self):
        # Введённый текст не трогаем, обновляем только списки и номер
        self.reload()

    def addressee_text(self, a):
        pos = self.chosen.index(a['id']) + 1 if a['id'] in self.chosen else 0
        return '%s%s\n%s %s' % ('%d. ' % pos if pos else '',
                                a['department'] + (' (из СЗ)' if a.get('_saved') else ''), a['head_position'],
                                docx.addressee_name(a))

    def update_picker(self):
        by_id = {a['id']: a for a in self.addressees}
        self.addr_list.blockSignals(True)
        for i in range(self.addr_list.count()):
            item = self.addr_list.item(i)
            item.setText(self.addressee_text(by_id[item.data(Qt.UserRole)]))
        self.addr_list.blockSignals(False)

    def addressee_toggled(self, item):
        aid = item.data(Qt.UserRole)
        if item.checkState() == Qt.Checked and aid not in self.chosen:
            self.chosen.append(aid)
        elif item.checkState() != Qt.Checked and aid in self.chosen:
            self.chosen.remove(aid)
        self.update_picker()
        self.update_preview()

    def filter_addressees(self):
        q = self.addr_filter.text().strip().lower()
        for i in range(self.addr_list.count()):
            item = self.addr_list.item(i)
            item.setHidden(bool(q) and q not in item.text().lower())

    def form_data(self):
        return {
            'topic_id': self.topic.currentData(),
            'configuration_control': self.configuration_control.isChecked(),
            'executor_id': self.executor.currentData(),
            'memo_date': self.date.date().toString('yyyy-MM-dd'),
            'body_rich': self.body.paragraphs(),
            'attachment': self.attachment.toPlainText(),
        }

    def filter_executors(self):
        q = self.executor_filter.text().strip().casefold()
        matches = 0
        for i in range(1, self.executor.count()):
            match = not q or q in self.executor.itemText(i).casefold()
            self.executor.view().setRowHidden(i, not match)
            matches += int(match)
        self.executor_empty.setVisible(bool(q) and not matches)

    def clear_form(self):
        """Очистить пользовательский ввод; дата и подписант остаются автоматическими."""
        self.topic.setCurrentIndex(0)
        self.configuration_control.setChecked(False)
        self.executor.setCurrentIndex(0)
        self.addr_filter.clear()
        self.executor_filter.clear()
        self.chosen = []
        self.addr_list.blockSignals(True)
        for i in range(self.addr_list.count()):
            self.addr_list.item(i).setCheckState(Qt.Unchecked)
        self.addr_list.blockSignals(False)
        self.update_picker()
        self.body.reset()
        self.template_picker.setCurrentIndex(0)
        self.attachment.clear()
        self.date.setDate(QDate.currentDate())
        self.update_preview()
        self.topic.setFocus()

    def update_preview(self):
        if not self.store or not hasattr(self, 'prefix'):
            return
        d = self.form_data()
        year = int(d['memo_date'][:4])
        if year not in self.next_numbers:
            self.next_numbers[year] = actions.next_number(self.store, year)
        reg = (self.edit_snapshot['memo']['reg_number'] if self.edit_snapshot else
               docx.format_reg_number(self.prefix, self.next_numbers[year], year))
        topic = next((t for t in self.topics if t['id'] == d['topic_id']), {})
        executor = next((e for e in self.employees if e['id'] == d['executor_id']), {})
        by_id = {a['id']: a for a in self.addressees}
        signer = self.signer or {}
        self.sheet.show_memo({
            'reg_number': reg, 'memo_date': d['memo_date'], 'topic_name': topic.get('name'),
            'configuration_control': d['configuration_control'],
            'body': docx.rich_plain_text(d['body_rich']), 'body_rich': docx.dump_rich(d['body_rich']), 'attachment': d['attachment'], 'org_name': self.org_name,
            'city': self.city, 'signer_name': signer.get('full_name'),
            'signer_position': signer.get('position'), 'executor_name': executor.get('full_name'),
            'executor_phone': executor.get('phone'),
        }, [by_id[i] for i in self.chosen], preview=True)
        self.number_note.setText('Редактируется %s. Номер сохраняется; дата — в пределах года номера. '
                                 'Подписант и значения «из СЗ» взяты из сохранённой записки.' % reg
                                 if self.edit_snapshot else 'Номер %s закрепится при сохранении.' % reg)

    def cancel_edit(self):
        pass  # используется формой редактирования

    def reload_saved(self):
        pass

    def show_previous_draft(self):
        pass

    def create(self):
        ok, result = self.win.act(lambda: actions.create_memo(self.store, self.form_data(), list(self.chosen)))
        if not ok:
            return
        memo_id, doc_error = result
        reg = self.store.one('SELECT reg_number FROM memos WHERE id = ?', (memo_id,))['reg_number']
        self.chosen = []
        self.configuration_control.setChecked(False)
        self.body.reset()
        self.template_picker.setCurrentIndex(0)
        self.attachment.clear()
        self.date.setDate(QDate.currentDate())
        self.win.navigate('memo', memo_id)
        if doc_error:
            self.win.flash('Записка %s сохранена в реестре, но документ Word создать не удалось: %s'
                           % (reg, doc_error), 'error')
        else:
            self.win.flash('Записка %s создана, документ Word сохранён в папку.' % reg)


class EditMemoPage(NewMemoPage):
    """Та же форма и предпросмотр, но отдельный экземпляр сохраняет черновик новой СЗ."""
    def __init__(self, win):
        self.baseline = None
        self.pending_document = False
        self.previous_draft = None
        super().__init__(win)
        self.form_title.setText('Редактирование СЗ')
        self.submit.setText('Сохранить изменения и обновить Word')
        self.clear_btn.hide()
        self.signer_change.hide()
        self.cancel_edit_btn.show()

    def state(self):
        return json.dumps([self.form_data(), self.chosen], ensure_ascii=False, sort_keys=True)

    def has_unsaved_changes(self):
        return bool(self.edit_snapshot and (self.pending_document or self.state() != self.baseline))

    def show_memo(self, memo_id):
        snapshot = actions.load_memo_for_edit(self.store, memo_id)
        if not self.edit_snapshot or self.edit_snapshot['memo']['id'] != memo_id:
            self.previous_draft = None
        self.edit_snapshot = snapshot
        self.edit_version = snapshot['version']
        self.baseline = None
        self.pending_document = False
        self.chosen = [-i-1 for i in range(len(snapshot['addressees']))]
        super().reload()
        m = snapshot['memo']
        self.topic.setCurrentIndex(self.topic.findData(-1))
        self.configuration_control.setChecked(bool(m.get('configuration_control')))
        self.executor.setCurrentIndex(self.executor.findData(-1))
        self.addr_filter.clear()
        self.executor_filter.clear()
        self.date.setDateRange(QDate(m['year'], 1, 1), QDate(m['year'], 12, 31))
        self.date.setDate(QDate.fromString(m['memo_date'], 'yyyy-MM-dd'))
        rich = docx.parse_rich(m['body_rich'])
        if rich:
            self.body.set_paragraphs(rich)
        else:
            self.body.set_text(m['body'])
        self.attachment.setPlainText(m['attachment'])
        self.reload_saved_btn.hide()
        self.previous_draft_btn.setVisible(self.previous_draft is not None)
        self.submit.setEnabled(True)
        self.submit.setText('Сохранить изменения и обновить Word')
        self.update_preview()
        self.baseline = self.state()

    def reload(self):
        pass  # повторный вход не должен затирать редактируемый текст

    def on_external_change(self):
        pass  # версия проверяется при сохранении; введённые данные остаются в форме

    def create(self):
        if not self.edit_snapshot:
            return

        def save():
            try:
                return actions.update_memo(self.store, self.edit_snapshot, self.edit_version,
                                           self.form_data(), list(self.chosen))
            except actions.MemoConflict as e:
                return {'conflict': str(e)}

        ok, result = self.win.act(save)
        if not ok:
            return
        if result.get('conflict'):
            self.win.flash(result['conflict'], 'error')
            self.reload_saved_btn.show()
            self.submit.setEnabled(False)
            return
        self.edit_version = result['version']
        self.baseline = self.state()
        self.pending_document = bool(result['document_error'])
        if self.pending_document:
            self.submit.setText('Повторить сохранение и обновление Word')
            self.win.flash('Изменения сохранены в реестре, но Word не обновлён. %s '
                           'Форма сохранена; после устранения причины нажмите повторное сохранение.'
                           % result['document_error'], 'error')
            return
        memo_id = self.edit_snapshot['memo']['id']
        self.win.navigate('memo', memo_id)
        self.win.flash('Изменения сохранены. Документ Word обновлён; предыдущая версия сохранена в папке документа.')

    def cancel_edit(self):
        self.win.navigate('memo', self.edit_snapshot['memo']['id'])

    def reload_saved(self):
        data = self.form_data()
        self.previous_draft = ('Текст СЗ:\n' + docx.rich_plain_text(data['body_rich'])
                               + '\n\nПриложение:\n' + data['attachment'])
        ok, _ = self.win.act(lambda: self.show_memo(self.edit_snapshot['memo']['id']))
        if ok:
            self.win.flash('СЗ перечитана. Ваш предыдущий текст доступен отдельной кнопкой для сравнения.')

    def show_previous_draft(self):
        dialog = QDialog(self)
        dialog.setWindowTitle('Ваш предыдущий текст')
        layout = QVBoxLayout(dialog)
        text = QTextBrowser()
        text.setPlainText(self.previous_draft or '')
        layout.addWidget(text)
        layout.addWidget(button('Закрыть', on_click=dialog.accept))
        dialog.resize(650, 500)
        dialog.exec_()


# ---------- Реестр ----------

class RegistryPage(Page):
    BODY_PREVIEW_LIMIT = 200  # символов текста до многоточия
    PAGE_SIZE = 25
    NOT_ISSUED_ROLE = Qt.UserRole + 1
    TOPIC_WIDTH_CHARS = 10  # ориентир для ширины колонки тематики

    def __init__(self, win):
        super().__init__(win)
        self.page = 0
        self.page_count = 1
        self._filter_state = None
        self._pdf_pending = None
        self._pdf_results = SimpleQueue()
        self._pdf_timer = QTimer(self)
        self._pdf_timer.setInterval(75)
        self._pdf_timer.timeout.connect(self._apply_pdf_results)
        lay = page_layout(self)
        lay.addWidget(hbox(label('Реестр', 'title'), None,
                           button('Новая СЗ', 'primary', lambda: self.win.navigate('new')),
                           stretch_end=False))

        self.q = QLineEdit()
        self.q.setPlaceholderText('Номер СЗ или СЭД, тема, адресат, исполнитель, текст')
        self.q.setClearButtonEnabled(True)
        self.topic = QComboBox()
        self.year = QComboBox()
        self.executor_filter = QComboBox()
        self.executor_filter.setAccessibleName('Фильтр по исполнителю')
        self.addressee_filter = QComboBox()
        self.addressee_filter.setAccessibleName('Фильтр по адресату')
        self.reset = button('Сбросить', on_click=self.reset_filters)
        bar = QHBoxLayout()
        bar.setSpacing(8)
        bar.addWidget(self.q, 3)
        bar.addWidget(self.topic, 2)
        bar.addWidget(self.year, 1)
        bar.addWidget(self.reset)
        lay.addLayout(bar)
        people_bar = QHBoxLayout()
        people_bar.setSpacing(8)
        people_bar.addWidget(label('Исполнитель'))
        people_bar.addWidget(self.executor_filter, 1)
        people_bar.addWidget(label('Адресат'))
        people_bar.addWidget(self.addressee_filter, 1)
        self.missing_sed = QCheckBox('Без номера СЭД')
        people_bar.addWidget(self.missing_sed)
        lay.addLayout(people_bar)

        # Поиск по мере ввода, с небольшой задержкой
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.setInterval(250)
        self.timer.timeout.connect(self.reload)
        self.q.textChanged.connect(lambda: self.timer.start())
        self.topic.currentIndexChanged.connect(lambda: self.reload())
        self.year.currentIndexChanged.connect(lambda: self.reload())
        self.executor_filter.currentIndexChanged.connect(lambda: self.reload())
        self.addressee_filter.currentIndexChanged.connect(lambda: self.reload())
        self.missing_sed.toggled.connect(lambda: self.reload())

        self.table = read_only_table(['Номер', 'Номер СЭД', 'Дата', 'Тематика', 'Текст СЗ', 'Кому', 'Исполнитель'])
        self.table.setShowGrid(True)
        self.row_height_timer = QTimer(self)
        self.row_height_timer.setSingleShot(True)
        self.row_height_timer.timeout.connect(self.table.resizeRowsToContents)
        header = self.table.horizontalHeader()
        header.sectionResized.connect(self.schedule_row_heights)
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.Fixed)
        header.setSectionResizeMode(4, QHeaderView.Stretch)
        char_width = self.table.fontMetrics().averageCharWidth()
        self.table.setColumnWidth(1, char_width * 20 + 16)
        self.table.setColumnWidth(3, char_width * self.TOPIC_WIDTH_CHARS + 16)
        for col in (5, 6):
            self.table.setColumnWidth(col, char_width * 18 + 16)
        self.table.cellDoubleClicked.connect(lambda row, col: self.open_selected())
        self.table.itemSelectionChanged.connect(self.update_buttons)
        lay.addWidget(self.table, 1)

        self.count = label('', 'muted')
        self.open_btn = button('Открыть', on_click=self.open_selected)
        self.word_btn = button('Открыть Word', on_click=self.open_word)
        lay.addWidget(hbox(self.open_btn, self.word_btn, None, self.count, stretch_end=False))
        self.prev_btn = button('← Назад', on_click=lambda: self.change_page(-1))
        self.next_btn = button('Далее →', on_click=lambda: self.change_page(1))
        self.page_label = label('', 'muted')
        lay.addWidget(hbox(self.prev_btn, self.page_label, self.next_btn))

    def reload(self):
        s = self.store
        fill_combo(self.topic, s.all('SELECT * FROM topics ORDER BY name'), lambda t: t['name'], 'Все тематики')
        # Исторические значения из СЗ доступны и после изменения/удаления справочника.
        fill_combo(self.executor_filter, s.all(
            "SELECT DISTINCT executor_name AS id FROM memos WHERE executor_name <> '' ORDER BY executor_name"),
            lambda r: r['id'], 'Все исполнители')
        fill_combo(self.addressee_filter, s.all(
            "SELECT DISTINCT department AS id FROM memo_addressees WHERE department <> '' ORDER BY department"),
            lambda r: r['id'], 'Все адресаты')
        years = [r['year'] for r in s.all('SELECT DISTINCT year FROM memos ORDER BY year DESC')]
        current = self.year.currentData()
        self.year.blockSignals(True)
        self.year.clear()
        self.year.addItem('Все годы', None)
        for y in years:
            self.year.addItem(str(y), y)
        self.year.setCurrentIndex(max(0, self.year.findData(current)) if current else 0)
        self.year.blockSignals(False)

        q = self.q.text().strip()
        filters = (q, self.topic.currentData(), self.year.currentData(),
                   self.executor_filter.currentData(), self.addressee_filter.currentData(),
                   self.missing_sed.isChecked())
        if filters != self._filter_state:
            self.page = 0
            self._filter_state = filters
        result = actions.search_memos_page(s, *filters[:5], page=self.page, page_size=self.PAGE_SIZE,
                                          missing_sed=filters[5])
        memos = result['memos']
        self.page, self.page_count = result['page'], result['page_count']
        addr = {}
        if memos:
            ids = [m['id'] for m in memos]
            placeholders = ','.join('?' for _ in ids)
            for a in s.all('SELECT * FROM memo_addressees WHERE memo_id IN (%s) '
                           'ORDER BY memo_id, ord' % placeholders, ids):
                addr.setdefault(a['memo_id'], []).append(a)
        total, matched = result['total'], result['matched']

        selected = self.selected_id()
        self.table.clearSelection()
        self.table.setRowCount(len(memos))
        for row, m in enumerate(memos):
            lst = addr.get(m['id'], [])
            to = '\n'.join(a['department'] for a in lst[:2]) + \
                ('\nи ещё %d' % (len(lst) - 2) if len(lst) > 2 else '')
            body = m.get('body') or ''
            compact = ' '.join(body.split())
            preview = (compact[:self.BODY_PREVIEW_LIMIT].rstrip() + '…'
                       if len(compact) > self.BODY_PREVIEW_LIMIT else compact)
            values = [m['reg_number'], scans.sed_label(m), docx.format_date(m['memo_date']), m['topic_name'],
                      preview, to, m['executor_name']]
            # Подсказка доступна над любой ячейкой записки; теги из текста
            # показываем буквально, исходные переносы сохраняем.
            tooltip = '<qt>%s</qt>' % esc(body).replace('\n', '<br>') if body else ''
            for col, value in enumerate(values):
                if col == 3:
                    value = self.table.fontMetrics().elidedText(
                        ' '.join(str(value or '').split()), Qt.ElideRight,
                        self.table.columnWidth(3) - 12)
                item = cell(value, m['id'])
                item.setToolTip(('<qt><b>Тематика:</b> %s<br><br>%s</qt>' % (
                    esc(m['topic_name']), esc(body).replace('\n', '<br>'))) if col == 3 else tooltip)
                if m['not_issued']:
                    item.setData(self.NOT_ISSUED_ROLE, True)
                    self.mark_cell(item, 'Не выдавалась', '#e9ebef')
                self.table.setItem(row, col, item)
            if m['id'] == selected:
                self.table.selectRow(row)
        self.schedule_row_heights()
        folders = [(m['id'], s.abs_path('/'.join(scans.memo_folder(s, m)))) for m in memos]
        self._pdf_pending = (s.root, folders)
        if not self._pdf_timer.isActive():
            self._start_pdf_check()

        filtered = bool(q or self.topic.currentData() or self.year.currentData()
                        or self.executor_filter.currentData() or self.addressee_filter.currentData()
                        or self.missing_sed.isChecked())
        self.reset.setVisible(filtered)
        if not total:
            self.count.setText('Здесь появятся созданные служебные записки.')
        elif not memos:
            self.count.setText('По этим условиям ничего не нашлось.')
        else:
            first = self.page * self.PAGE_SIZE + 1
            last = first + len(memos) - 1
            self.count.setText('%d–%d из %d%s' % (
                first, last, matched, ' (всего %d)' % total if filtered else ''))
        self.page_label.setText('Страница %d из %d' % (self.page + 1, self.page_count)
                                if matched else 'Нет записей')
        self.prev_btn.setEnabled(self.page > 0)
        self.next_btn.setEnabled(self.page + 1 < self.page_count)
        self.update_buttons()

    def showEvent(self, event):
        super().showEvent(event)
        self.schedule_row_heights()

    def schedule_row_heights(self):
        # Высота переноса зависит от ширины столбцов после размещения реестра.
        self.row_height_timer.start(0)

    def _start_pdf_check(self):
        root, folders = self._pdf_pending
        self._pdf_pending = None
        if not folders:
            return
        results = self._pdf_results

        def check():
            results.put({memo_id: scans.folder_has_pdf(folder, root) for memo_id, folder in folders})

        # Один проход за раз. Из ожидающих запросов остаётся только текущая страница.
        Thread(target=check, daemon=True).start()
        self._pdf_timer.start()

    def _apply_pdf_results(self):
        try:
            statuses = self._pdf_results.get_nowait()
        except Empty:
            return
        self._pdf_timer.stop()
        if self._pdf_pending is not None:
            self._start_pdf_check()
            return
        for row in range(self.table.rowCount()):
            memo_id = self.table.item(row, 0).data(Qt.UserRole)
            if memo_id not in statuses or statuses[memo_id] is True:
                continue
            missing = statuses[memo_id] is False
            message = ('В папке СЗ нет PDF.' if missing else 'Не удалось проверить наличие PDF.')
            for col in range(self.table.columnCount()):
                item = self.table.item(row, col)
                color = '#fdecec' if missing and not item.data(self.NOT_ISSUED_ROLE) else None
                self.mark_cell(item, message, color)

    @staticmethod
    def mark_cell(item, message, color=None):
        tooltip = item.toolTip()
        item.setToolTip('<qt><b>%s</b>%s</qt>' % (
            esc(message), '<br><br>' + tooltip[4:-5] if tooltip else ''))
        previous = item.data(Qt.AccessibleDescriptionRole)
        item.setData(Qt.AccessibleDescriptionRole, ' · '.join(filter(None, (previous, message))))
        if color:
            item.setBackground(QColor(color))

    def change_page(self, step):
        self.timer.stop()
        self.page = min(max(0, self.page + step), self.page_count - 1)
        self.reload()

    def reset_filters(self):
        self.timer.stop()
        self.page = 0
        widgets = (self.q, self.topic, self.year, self.executor_filter, self.addressee_filter, self.missing_sed)
        for w in widgets:
            w.blockSignals(True)
        self.q.clear()
        self.topic.setCurrentIndex(0)
        self.year.setCurrentIndex(0)
        self.executor_filter.setCurrentIndex(0)
        self.addressee_filter.setCurrentIndex(0)
        self.missing_sed.setChecked(False)
        for w in widgets:
            w.blockSignals(False)
        self.reload()

    def selected_id(self):
        items = self.table.selectedItems()
        return items[0].data(Qt.UserRole) if items else None

    def update_buttons(self):
        has = self.selected_id() is not None
        self.open_btn.setEnabled(has)
        self.word_btn.setEnabled(has)

    def open_selected(self):
        memo_id = self.selected_id()
        if memo_id is not None:
            self.win.navigate('memo', memo_id)

    def open_word(self):
        memo_id = self.selected_id()
        if memo_id is not None:
            self.win.open_memo_document(memo_id)


# ---------- Просмотр СЗ ----------

class PdfDropArea(QFrame):
    file_dropped = pyqtSignal(str)
    virtual_dropped = pyqtSignal(object)
    rejected = pyqtSignal(str)
    choose_requested = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setObjectName('panel')
        self.setAcceptDrops(True)
        self.setAccessibleName('Загрузка скана PDF для текущей СЗ')
        lay = QVBoxLayout(self)
        lay.addWidget(label('Перетащите сюда один PDF из Проводника или Outlook', 'panelTitle', wrap=True))
        lay.addWidget(label('После выбора файла укажите номер СЭД. Исходный файл останется на месте.', 'hint', wrap=True))
        lay.addWidget(button('Выбрать PDF', on_click=self.choose_requested.emit))

    @staticmethod
    def local_pdf(mime):
        urls = mime.urls() if mime.hasUrls() else []
        if len(urls) == 1 and urls[0].isLocalFile():
            path = urls[0].toLocalFile()
            if os.path.isfile(path) and path.lower().endswith('.pdf'):
                return path
        return None

    def dragEnterEvent(self, event):
        if self.isEnabled() and (self.local_pdf(event.mimeData()) or scans.outlook_pdf_name(event.mimeData())):
            event.setDropAction(Qt.CopyAction)
            event.accept()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        self.dragEnterEvent(event)

    def dropEvent(self, event):
        path = self.local_pdf(event.mimeData())
        if self.isEnabled() and path:
            event.setDropAction(Qt.CopyAction)
            event.accept()
            self.file_dropped.emit(path)
        elif self.isEnabled() and scans.outlook_pdf_name(event.mimeData()):
            event.setDropAction(Qt.CopyAction)
            event.accept()
            try:
                data = scans.outlook_pdf_bytes(event.mimeData())
            except Exception as e:
                self.rejected.emit(str(e))
                return
            self.virtual_dropped.emit(data)
        else:
            event.ignore()


class SedNumberDialog(QDialog):
    def __init__(self, parent, initial='', memo=None, in_paper=False):
        super().__init__(parent)
        self.memo = memo or {}
        self.setWindowTitle('Номер СЭД для скана PDF')
        lay = QVBoxLayout(self)
        lay.addWidget(label('Введите номер из другой системы', 'panelTitle'))
        self.number = QLineEdit(initial)
        self.number.setMaxLength(120)
        self.number.setAccessibleName('Номер СЭД')
        self.number.setPlaceholderText('1/441062/1100/СЗ')
        lay.addWidget(self.number)
        self.paper = QCheckBox('В бумаге')
        self.paper.setChecked(in_paper)
        lay.addWidget(self.paper)
        self.filename = label('', 'hint', wrap=True)
        lay.addWidget(self.filename)
        self.error = label('', 'warn', wrap=True)
        self.error.hide()
        lay.addWidget(self.error)
        lay.addWidget(hbox(button('Сохранить PDF', 'primary', self.validate),
                           button('Отмена', on_click=self.reject)))
        self.number.textChanged.connect(self.update_name)
        self.paper.toggled.connect(self.update_name)
        self.number.returnPressed.connect(self.validate)
        self.update_name()
        self.resize(480, 200)

    def update_name(self):
        self.number.setEnabled(not self.paper.isChecked())
        try:
            self.filename.setText('Имя файла: ' + scans.scan_name(self.memo, self.number.text(), self.paper.isChecked()))
        except Exception:
            self.filename.setText('Пример: 1/441062/1100/СЗ → 1_441062_1100_СЗ.pdf')

    def validate(self):
        try:
            self.in_paper = self.paper.isChecked()
            self.value = '' if self.in_paper else scans.clean_number(self.number.text())
        except Exception as e:
            self.error.setText(str(e))
            self.error.show()
            self.number.setFocus()
            return
        self.accept()


class MemoPage(Page):
    def __init__(self, win):
        super().__init__(win)
        self.setAcceptDrops(True)
        self.memo_id = None
        self.memo = None
        self.sed_dirty = False
        self.word_path = None
        self.print_process = None
        self.print_timer = QTimer(self)
        self.print_timer.setInterval(250)
        self.print_timer.timeout.connect(self.check_print)

        side = QWidget()
        lay = page_layout(side)
        lay.addWidget(hbox(button('← Реестр', 'link', lambda: self.win.navigate('list'))))
        self.reg = label('', 'reg')
        self.reg.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.reg)
        box, box_lay = panel()
        self.details = label('', wrap=True)
        self.details.setTextInteractionFlags(Qt.TextSelectableByMouse)
        box_lay.addWidget(self.details)
        self.not_issued = QCheckBox('Не выдавалась')
        self.not_issued.clicked.connect(self.save_not_issued)
        box_lay.addWidget(self.not_issued)
        lay.addWidget(box)

        scan_box, scan_lay = panel()
        scan_lay.addWidget(field_label('Номер СЭД'))
        self.sed_number = QLineEdit()
        self.sed_number.setAcceptDrops(False)  # PDF не должен вставляться в поле как текст
        self.sed_number.setMaxLength(120)
        self.sed_number.setPlaceholderText('1/441062/1100/СЗ')
        self.sed_number.setAccessibleName('Номер СЭД')
        self.sed_number.textEdited.connect(self.sed_edited)
        scan_lay.addWidget(self.sed_number)
        self.paper = QCheckBox('В бумаге')
        self.paper.toggled.connect(self.paper_toggled)
        scan_lay.addWidget(self.paper)
        self.save_sed_btn = button('Сохранить номер СЭД', on_click=self.save_sed_number)
        scan_lay.addWidget(self.save_sed_btn)
        scan_lay.addWidget(label('Номер можно сохранить без загрузки PDF. При изменении номера '
                                'привязанный скан переименуется.', 'hint', wrap=True))
        self.scan_status = label('', 'muted', wrap=True)
        scan_lay.addWidget(self.scan_status)
        self.open_scan_btn = button('Открыть скан PDF', on_click=self.open_scan)
        scan_lay.addWidget(self.open_scan_btn)
        lay.addWidget(scan_box)
        self.drop_area = PdfDropArea()
        self.drop_area.file_dropped.connect(self.upload_scan)
        self.drop_area.virtual_dropped.connect(self.upload_virtual_scan)
        self.drop_area.rejected.connect(lambda message: self.win.flash(message, 'error'))
        self.drop_area.choose_requested.connect(self.choose_scan)
        lay.addWidget(self.drop_area)

        self.word_btn = button('Открыть Word', 'primary', self.open_word)
        self.print_btn = button('Печать…', on_click=self.print_word)
        self.update_print_button()
        self.folder_btn = button('Показать в папке', on_click=self.show_folder)
        self.edit_btn = button('Редактировать', on_click=lambda: self.win.navigate('edit', self.memo_id))
        self.delete_btn = button('Удалить из реестра', 'danger', self.delete)
        for b in (self.word_btn, self.print_btn, self.folder_btn, self.edit_btn, self.delete_btn):
            lay.addWidget(b)
        lay.addStretch(1)

        self.sheet = SheetView()
        self.sheet.setAcceptDrops(False)
        self.sheet.viewport().setAcceptDrops(False)
        splitter = QSplitter(Qt.Horizontal)
        splitter.addWidget(scrolled(side, horizontal=True))
        splitter.addWidget(sheet_frame(self.sheet))
        splitter.setStretchFactor(0, 4)
        splitter.setStretchFactor(1, 7)
        splitter.setSizes([380, 660])
        splitter.setChildrenCollapsible(False)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(splitter)

    def dragEnterEvent(self, event):
        self.drop_area.dragEnterEvent(event)

    def dragMoveEvent(self, event):
        self.drop_area.dragMoveEvent(event)

    def dropEvent(self, event):
        self.drop_area.dropEvent(event)

    def show_memo(self, memo_id):
        self.memo_id = memo_id
        self.sed_dirty = False
        self.reload()

    def reload(self):
        s = self.store
        self.memo = s.one('SELECT * FROM memos WHERE id = ?', (self.memo_id,))
        m = self.memo
        self.drop_area.setEnabled(bool(m))
        self.save_sed_btn.setEnabled(bool(m))
        self.sed_number.setEnabled(bool(m))
        self.paper.setEnabled(bool(m))
        self.not_issued.setEnabled(bool(m))
        self.not_issued.setChecked(bool(m and m['not_issued']))
        self.open_scan_btn.setEnabled(False)
        for b in (self.word_btn, self.folder_btn, self.edit_btn, self.delete_btn):
            b.setEnabled(bool(m))
        self.word_path = s.document_path(m['file_path']) if m else None
        self.update_print_button()
        if not m:
            self.reg.setText('Записки нет в реестре')
            self.details.setText('Её удалили. Вернитесь в реестр.')
            self.sheet.clear()
            return
        self.sed_number.setText(m['sed_number'])
        self.paper.blockSignals(True)
        self.paper.setChecked(bool(m['in_paper']))
        self.paper.blockSignals(False)
        self.sed_number.setEnabled(not self.paper.isChecked())
        self.sed_dirty = False
        scan = scans.document_path(s, m)
        self.open_scan_btn.setEnabled(bool(scan))
        self.scan_status.setText(os.path.basename(scan) if scan else 'Скан PDF не найден в папке СЗ.')
        addressees = s.memo_addressees(m['id'])
        path = self.word_path
        rows = [
            ('Дата', esc(docx.format_date(m['memo_date']))),
            ('Тематика', esc(m['topic_name'])),
            ('Кому', '<br>'.join(esc(a['department']) + (
                '<br><span style="color:#6b7385">%s %s</span>' % (
                    esc(a['head_position']).replace('\n', '<br>'), esc(docx.addressee_name(a)))
                if (a['head_position'], docx.addressee_name(a)) != (a['department'], '') else '')
                for a in addressees)),
        ]
        if m['signer_name']:
            rows.append(('Подписант', '%s<br><span style="color:#6b7385">%s</span>' % (
                esc(docx.short_name(m['signer_name'])), esc(m['signer_position']).replace('\n', '<br>'))))
        rows.append(('Исполнитель', esc(m['executor_name']) + (
            '<br><span style="color:#6b7385">%s</span>' % esc(m['executor_phone']) if m['executor_phone'] else '')))
        rows.append(('Создана', '%s в %s' % (docx.format_date(m['created_at'][:10]), esc(m['created_at'][11:16]))))
        rows.append(('Документ', '<span style="color:#6b7385">%s</span>' % esc(m['file_path']) if path else
                     '<span style="color:#b42318">Не найден в папке.</span> '
                     'Нажмите «Редактировать», затем сохраните СЗ для формирования Word.'))
        self.details.setText('<table cellspacing="0" cellpadding="3">%s</table>' % ''.join(
            '<tr><td style="color:#6b7385; padding-right:12px" valign="top">%s</td><td>%s</td></tr>' % r
            for r in rows))
        self.reg.setText(m['reg_number'])
        self.word_btn.setEnabled(bool(path))
        self.folder_btn.setEnabled(bool(path))
        # Записки прошлых версий не хранят шапку - показываем текущую из настроек
        memo = dict(m)
        if memo['org_name'] is None:
            memo['org_name'] = s.org_name
        self.sheet.show_memo(memo, addressees)

    def open_word(self):
        self.win.open_memo_document(self.memo_id)

    def update_print_button(self):
        if self.print_process is not None:
            hint = 'Завершите печать или закройте диалог Word.'
        elif not word_print.SUPPORTED:
            hint = 'Для печати нужен Microsoft Word в Windows.'
        elif not self.word_path:
            hint = 'Сначала сформируйте документ Word.'
        else:
            hint = ''
        self.print_btn.setEnabled(not hint)
        self.print_btn.setToolTip(hint)

    def print_word(self):
        if not self.print_btn.isEnabled():
            return
        if not os.path.isfile(self.word_path):
            self.word_path = None
            self.update_print_button()
            self.win.flash('Документ Word не найден. Сохраните СЗ заново для его формирования.', 'error')
            return
        try:
            self.print_process = word_print.start(self.word_path)
        except OSError:
            self.win.flash('Не удалось запустить печать. Проверьте наличие Windows PowerShell.', 'error')
            return
        self.update_print_button()
        self.print_timer.start()

    def check_print(self):
        status = self.print_process.poll()
        if status is None:
            return
        self.print_timer.stop()
        self.print_process = None
        self.update_print_button()
        if status == 1:
            self.win.flash('Не удалось запустить Microsoft Word. Проверьте, что он установлен.', 'error')
        elif status != 0:
            self.win.flash('Не удалось открыть документ или напечатать СЗ. Попробуйте печать из Word.', 'error')

    def save_not_issued(self, checked):
        ok, _ = self.win.act(lambda: actions.set_memo_not_issued(self.store, self.memo_id, checked))
        if ok:
            self.memo['not_issued'] = int(checked)
            self.win.flash('Отметка «Не выдавалась» установлена.' if checked else
                           'Отметка «Не выдавалась» снята.')
        else:
            self.not_issued.setChecked(bool(self.memo['not_issued']))

    def sed_edited(self):
        self.sed_dirty = True

    def paper_toggled(self):
        self.sed_number.setEnabled(not self.paper.isChecked())
        self.sed_dirty = True

    def has_unsaved_changes(self):
        return bool(self.memo and self.sed_dirty and
                    (self.paper.isChecked() != bool(self.memo['in_paper']) or
                     (not self.paper.isChecked() and self.sed_number.text().strip().upper() != self.memo['sed_number'])))

    def on_external_change(self):
        if not self.sed_dirty:
            self.reload()
        else:
            # Обновляем отметку независимо от несохранённого номера СЭД.
            row = self.store.one('SELECT not_issued FROM memos WHERE id = ?', (self.memo_id,))
            self.not_issued.setEnabled(row is not None)
            if row:
                self.memo['not_issued'] = row['not_issued']
            self.not_issued.setChecked(bool(row and row['not_issued']))

    def choose_scan(self):
        source, _ = QFileDialog.getOpenFileName(self, 'Выберите скан СЗ', '', 'PDF (*.pdf)')
        if source:
            self.upload_scan(source)

    def upload_scan(self, source):
        ok, _ = self.win.act(lambda: scans.check_pdf(source))
        if not ok:
            return
        was_dirty = self.sed_dirty
        self.sed_dirty = True  # обновления коллег не подменяют снимок во время диалога
        dialog = SedNumberDialog(self, self.sed_number.text(), self.memo, self.paper.isChecked())
        if dialog.exec_() != QDialog.Accepted:
            self.sed_dirty = was_dirty
            return
        self.sed_number.setText(dialog.value)
        self.paper.setChecked(dialog.in_paper)
        self.sed_dirty = True
        self.save_registration(source)

    def upload_virtual_scan(self, data):
        def upload():
            # Вложение не имеет постоянного пути. Временный PDF живёт до окончания
            # диалога и сохранения, затем удаляется и при отмене, и при ошибке.
            with tempfile.TemporaryDirectory(prefix='sz-outlook-') as directory:
                source = os.path.join(directory, 'attachment.pdf')
                with open(source, 'wb') as file:
                    file.write(data)
                self.upload_scan(source)
        try:
            upload()
        except Exception as e:
            self.win.report(e)

    def save_sed_number(self):
        self.save_registration()

    def save_registration(self, source=None):
        if not self.memo:
            return
        expected = (self.memo['sed_number'], self.memo['scan_path'], self.memo['in_paper'])

        def save(overwrite=False):
            try:
                return scans.save(self.store, self.memo_id, self.sed_number.text(),
                                  source_path=source, expected=expected, overwrite=overwrite,
                                  in_paper=self.paper.isChecked())
            except scans.ScanExists as e:
                return {'exists': str(e)}

        ok, result = self.win.act(save)
        if not ok:
            return
        if result.get('exists'):
            if not self.win.confirm(result['exists']):
                return
            ok, result = self.win.act(lambda: save(True))
            if not ok:
                return
        self.reload()
        status = 'Отметка «В бумаге» сохранена.' if result['in_paper'] else 'Номер СЭД сохранён.'
        self.win.flash(status + (' PDF сохранён в папку СЗ.' if source else
                       ' Скан привязан.' if result['scan_path'] else
                       ' PDF можно загрузить позже или поместить в папку СЗ под именем %s.'
                       % scans.scan_name(self.memo, result['sed_number'], bool(result['in_paper']))))

    def open_scan(self):
        scan = scans.document_path(self.store, self.memo)
        if scan:
            open_file(scan)
        else:
            self.win.flash('Скан PDF не найден. Загрузите его или проверьте папку СЗ.', 'error')

    def show_folder(self):
        path = self.store.document_path(self.memo and self.memo['file_path'])
        if path:
            show_in_folder(path)

    def delete(self):
        reg = self.memo['reg_number']
        if not self.win.confirm('Удалить %s из реестра? Документ Word в папке останется.' % reg):
            return
        ok, _ = self.win.act(lambda: actions.delete_memo(self.store, self.memo_id))
        if ok:
            self.win.navigate('list')
            self.win.flash('%s удалена из реестра. Документ Word остался в папке.' % reg)


# ---------- Статистика ----------

class StatsPage(Page):
    def __init__(self, win):
        super().__init__(win)
        self.as_table = False
        content = QWidget()
        lay = page_layout(content)
        self.year = QComboBox()
        self.year.currentIndexChanged.connect(lambda: self.reload())
        lay.addWidget(hbox(label('Статистика', 'title'), None, self.year, stretch_end=False))

        self.empty = label('', 'muted')
        lay.addWidget(self.empty)

        self.body = QWidget()
        body = QVBoxLayout(self.body)
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(12)
        lay.addWidget(self.body)

        head, head_lay = panel(QHBoxLayout)
        hero = QVBoxLayout()
        self.hero_value = label('', 'heroValue')
        self.hero_label = label('', 'muted')
        hero.addWidget(self.hero_value)
        hero.addWidget(self.hero_label)
        head_lay.addLayout(hero)
        head_lay.addStretch(1)
        self.tiles = []
        for _ in range(4):
            tile = QVBoxLayout()
            caption, value = label('', 'muted'), label('', 'tileValue')
            tile.addWidget(caption)
            tile.addWidget(value)
            head_lay.addSpacing(24)
            head_lay.addLayout(tile)
            self.tiles.append((caption, value))
        body.addWidget(head)

        chart_box, chart_lay = panel()
        self.toggle = button('Показать таблицей', on_click=self.toggle_table)
        chart_lay.addWidget(hbox(label('По месяцам', 'panelTitle'), None, self.toggle, stretch_end=False))
        self.chart = ColumnChart()
        chart_lay.addWidget(self.chart)
        self.month_table = read_only_table(['Месяц', 'СЗ'])
        self.month_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.month_table.setMinimumHeight(390)
        chart_lay.addWidget(self.month_table)
        body.addWidget(chart_box)

        grid = QGridLayout()
        grid.setSpacing(12)
        self.bars = {}
        for i, (kind, title) in enumerate([('topic', 'По тематикам'), ('addressee', 'По адресатам'),
                                           ('executor', 'По исполнителям')]):
            box, box_lay = panel()
            box_lay.addWidget(label(title, 'panelTitle'))
            bars = BarList()
            box_lay.addWidget(bars)
            grid.addWidget(box, 0, i, Qt.AlignTop)
            self.bars[kind] = bars
        body.addLayout(grid)
        lay.addStretch(1)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(scrolled(content))

    def toggle_table(self):
        self.as_table = not self.as_table
        self.reload()

    def reload(self):
        s = self.store
        now = datetime.date.today()
        years = [r['year'] for r in s.all('SELECT DISTINCT year FROM memos ORDER BY year DESC')]
        if now.year not in years:
            years.insert(0, now.year)
        year = self.year.currentData()
        if year not in years:
            year = now.year
        self.year.blockSignals(True)
        self.year.clear()
        for y in years:
            self.year.addItem(str(y), y)
        self.year.setCurrentIndex(years.index(year))
        self.year.blockSignals(False)

        is_current = year == now.year
        total = s.one('SELECT COUNT(*) AS n FROM memos WHERE year = ?', (year,))['n']
        self.body.setVisible(bool(total))
        self.empty.setVisible(not total)
        self.empty.setText('За %d год служебных записок нет.' % year)
        if not total:
            return
        all_time = s.one('SELECT COUNT(*) AS n FROM memos')['n']
        by_month = actions.month_counts(s, year)

        def distinct(col):
            return s.one('SELECT COUNT(DISTINCT %s) AS n FROM memos WHERE year = ?' % col, (year,))['n']

        if is_current:
            month_tile = ('В %s' % MONTHS_IN[now.month - 1], str(by_month[now.month - 1]))
        else:
            month_tile = ('В среднем за месяц', ('%.1f' % (total / 12)).replace('.', ',').replace(',0', ''))
        self.hero_value.setText(str(total))
        self.hero_label.setText('служебных записок за %d год' % year)
        tiles = [month_tile, ('Тематик', str(distinct('topic_name'))),
                 ('Исполнителей', str(distinct('executor_name'))), ('Всего в реестре', str(all_time))]
        for (caption, value), (c, v) in zip(self.tiles, tiles):
            caption.setText(c)
            value.setText(v)

        self.chart.set_data(by_month, MONTHS, ['%s %d: %d СЗ' % (MONTHS_FULL[i], year, n)
                                               for i, n in enumerate(by_month)],
                            now.month - 1 if is_current else -1)
        self.month_table.setRowCount(12)
        for i, n in enumerate(by_month):
            self.month_table.setItem(i, 0, cell(MONTHS_FULL[i]))
            self.month_table.setItem(i, 1, cell(n))
        self.chart.setVisible(not self.as_table)
        self.month_table.setVisible(self.as_table)
        self.toggle.setText('Показать график' if self.as_table else 'Показать таблицей')
        for kind, bars in self.bars.items():
            bars.set_data(actions.group_counts(s, kind, year), total)


# ---------- Справочники ----------

class DirectoryTab(QWidget):
    def __init__(self, page, kind):
        super().__init__()
        self.page = page
        self.win = page.win
        self.kind = kind
        self.spec = actions.DIRECTORIES[kind]
        self.edit_id = None
        self.rows = []

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 12, 0, 0)
        lay.setSpacing(12)
        box, box_lay = panel()
        self.form_title = label('Добавить запись', 'panelTitle')
        box_lay.addWidget(self.form_title)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)
        form.setRowWrapPolicy(QFormLayout.WrapLongRows)
        self.inputs = {}
        for name, title, required, multiline in self.spec['fields']:
            if multiline:
                w = QPlainTextEdit()
                w.setFixedHeight(54)
                w.setPlaceholderText('Enter - перенос строки')
            else:
                w = QLineEdit()
                w.returnPressed.connect(self.save)
            self.inputs[name] = w
            form.addRow(field_label(title, optional=not required), w)
        box_lay.addLayout(form)
        self.save_btn = button('Добавить', 'primary', self.save)
        self.cancel_btn = button('Отмена', on_click=self.cancel)
        box_lay.addWidget(hbox(self.save_btn, self.cancel_btn))
        lay.addWidget(box)

        short_headers = {'head_position': 'Должность', 'head_name': 'ФИО руководителя',
                         'head_name_dative': 'ФИО для СЗ'}
        headers = [short_headers.get(f[0], f[1]) for f in self.spec['fields']]
        if self.spec.get('signer'):
            headers.append('Подписант')
        self.table = read_only_table(headers)
        for col, field in enumerate(self.spec['fields']):
            self.table.horizontalHeaderItem(col).setToolTip(field[1])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Stretch)
        if self.spec.get('signer'):
            header.setSectionResizeMode(len(headers) - 1, QHeaderView.ResizeToContents)
        self.table.cellDoubleClicked.connect(lambda row, col: self.edit_selected())
        self.table.itemSelectionChanged.connect(self.update_buttons)
        self.table.itemChanged.connect(self.item_changed)
        lay.addWidget(self.table, 1)
        self.edit_btn = button('Изменить', on_click=self.edit_selected)
        self.delete_btn = button('Удалить', 'danger', self.delete_selected)
        self.count = label('', 'muted', wrap=True)
        lay.addWidget(hbox(self.edit_btn, self.delete_btn, None, self.count, stretch_end=False))
        self.set_editing(None)

    @property
    def store(self):
        return self.win.store

    def reload(self):
        self.rows = actions.directory_rows(self.store, self.kind)
        if self.edit_id is not None and not any(r['id'] == self.edit_id for r in self.rows):
            self.set_editing(None)
        fields = self.spec['fields']
        signer = next((r for r in self.rows if r.get('is_signer')), None)
        self.table.blockSignals(True)
        self.table.setRowCount(len(self.rows))
        for row, r in enumerate(self.rows):
            for col, f in enumerate(fields):
                item = cell(r[f[0]] or '—', r['id'])
                item.setToolTip(item.text())
                self.table.setItem(row, col, item)
            if self.spec.get('signer'):
                self.table.setItem(row, len(fields), self.signer_item(r, signer))
            if any('\n' in str(r[f[0]] or '') for f in fields):
                self.table.resizeRowToContents(row)
        self.table.blockSignals(False)
        self.count.setText('Записей: %d' % len(self.rows) if self.rows else
                           'Справочник «%s» пока пуст. Добавьте первую запись в форме выше.' % self.spec['title'])
        self.update_buttons()

    def signer_item(self, row, current):
        """Подписант один: пока галочка стоит у одного сотрудника, у остальных она заблокирована."""
        item = cell('', row['id'])
        item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsSelectable | Qt.ItemIsEnabled)
        item.setCheckState(Qt.Checked if row['is_signer'] else Qt.Unchecked)
        if current and current['id'] != row['id']:
            item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsSelectable)
            item.setToolTip('Подписант уже назначен: %s. Сначала снимите галочку у него.'
                            % docx.short_name(current['full_name']))
        return item

    def item_changed(self, item):
        if self.spec.get('signer') and item.column() == len(self.spec['fields']):
            self.set_signer(item.data(Qt.UserRole), item.checkState() == Qt.Checked)

    def set_signer(self, employee_id, on):
        ok, _ = self.win.act(lambda: actions.set_signer(self.store, employee_id, on))
        if ok:
            self.win.flash('Подписант назначен. Он будет подставляться в новые записки.' if on
                           else 'Подписант снят.')
        # Перерисовываем после выхода из обработчика галочки
        QTimer.singleShot(0, self.reload)

    def selected(self):
        items = self.table.selectedItems()
        if not items:
            return None
        rid = items[0].data(Qt.UserRole)
        return next((r for r in self.rows if r['id'] == rid), None)

    def update_buttons(self):
        has = self.selected() is not None
        self.edit_btn.setEnabled(has)
        self.delete_btn.setEnabled(has)

    def set_editing(self, row):
        self.edit_id = row['id'] if row else None
        for name, w in self.inputs.items():
            value = row[name] if row else ''
            if isinstance(w, QPlainTextEdit):
                w.setPlainText(value or '')
            else:
                w.setText(value or '')
        self.form_title.setText('Изменить запись' if row else 'Добавить запись')
        self.save_btn.setText('Сохранить' if row else 'Добавить')
        self.cancel_btn.setVisible(bool(row))
        if row:
            next(iter(self.inputs.values())).setFocus()

    def edit_selected(self):
        row = self.selected()
        if row:
            self.set_editing(row)

    def cancel(self):
        self.set_editing(None)

    def values(self):
        return {name: (w.toPlainText() if isinstance(w, QPlainTextEdit) else w.text())
                for name, w in self.inputs.items()}

    def save(self):
        editing = self.edit_id is not None
        ok, _ = self.win.act(lambda: actions.save_directory_row(self.store, self.kind, self.values(), self.edit_id))
        if ok:
            self.win.flash('Изменения сохранены.' if editing else 'Запись добавлена.')
            self.set_editing(None)
            self.reload()

    def delete_selected(self):
        row = self.selected()
        if not row or not self.win.confirm('Удалить запись? В уже созданных записках данные сохранятся.'):
            return
        ok, _ = self.win.act(lambda: actions.delete_directory_row(self.store, self.kind, row['id']))
        if ok:
            self.win.flash('Запись удалена.')
            self.reload()


class SettingsTab(QWidget):
    def __init__(self, page):
        super().__init__()
        self.win = page.win
        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(0, 12, 0, 0)
        lay.setSpacing(12)

        box, f = panel()
        f.addWidget(field_label('Наименование организации'))
        self.org_name = QPlainTextEdit()
        self.org_name.setPlaceholderText('Каждая строка шапки с новой строки')
        self.org_name.setFixedHeight(80)
        f.addWidget(self.org_name)
        f.addWidget(label('Печатается в шапке по центру полужирным. Переносы строк сохраняются как введены.', 'hint', wrap=True))
        f.addWidget(field_label('Город'))
        self.city = QLineEdit()
        self.city.setPlaceholderText('Например, Москва')
        self.city.setMaximumWidth(320)
        f.addWidget(self.city)
        f.addWidget(label('Печатается под заголовком «СЛУЖЕБНАЯ ЗАПИСКА».', 'hint', wrap=True))
        f.addWidget(field_label('Префикс номера'))
        self.prefix = QLineEdit()
        self.prefix.setMaxLength(20)
        self.prefix.setMaximumWidth(320)
        self.prefix.textChanged.connect(self.update_example)
        f.addWidget(self.prefix)
        self.example = label('', 'hint', wrap=True)
        f.addWidget(self.example)
        f.addWidget(field_label('Папка для документов Word'))
        self.output_dir = QLineEdit()
        f.addWidget(self.output_dir)
        f.addWidget(label('Внутри общей папки, например «%s» или «Документы/СЗ». '
                          'Подпапки по годам создаются сами.' % DEFAULT_OUTPUT_DIR, 'hint', wrap=True))
        f.addSpacing(4)
        f.addWidget(hbox(button('Сохранить настройки', 'primary', self.save)))
        lay.addWidget(box)

        box, f = panel()
        f.addWidget(label('Общая папка на этом компьютере', 'panelTitle'))
        self.folder = label('', wrap=True)
        self.folder.setTextInteractionFlags(Qt.TextSelectableByMouse)
        f.addWidget(self.folder)
        f.addWidget(label('Здесь лежат база (data/memos.db) и документы Word. '
                          'Настройка запоминается только для этого пользователя Windows.', 'hint', wrap=True))
        f.addWidget(hbox(button('Выбрать другую папку…', on_click=self.win.choose_folder)))
        lay.addWidget(box)
        lay.addStretch(1)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(scrolled(content))

    def reload(self):
        s = self.win.store
        self.org_name.setPlainText(s.org_name)
        self.city.setText(s.city)
        self.prefix.setText(s.number_prefix)
        self.output_dir.setText(s.output_dir)
        self.folder.setText(s.root)

    def on_external_change(self):
        pass  # не затираем то, что пользователь сейчас вводит

    def update_example(self):
        prefix = self.prefix.text().strip() or DEFAULT_NUMBER_PREFIX
        self.example.setText('Номер выглядит так: %s. Уже созданные записки сохраняют свои номера.'
                             % docx.format_reg_number(prefix, 1, datetime.date.today().year))

    def save(self):
        ok, _ = self.win.act(lambda: actions.save_settings(
            self.win.store, self.org_name.toPlainText(), self.city.text(), self.prefix.text(),
            self.output_dir.text()))
        if ok:
            self.win.flash('Настройки сохранены.')
            self.reload()
            self.win.update_side()


class DirsPage(Page):
    KINDS = ['employees', 'addressees', 'topics', 'templates', 'settings']

    def __init__(self, win):
        super().__init__(win)
        lay = page_layout(self, 'Справочники')
        self.tabs = QTabWidget()
        self.tab_widgets = {}
        for kind in self.KINDS:
            w = (SettingsTab(self) if kind == 'settings' else
                 TemplatesTab(self) if kind == 'templates' else DirectoryTab(self, kind))
            self.tab_widgets[kind] = w
            self.tabs.addTab(w, 'Настройки' if kind == 'settings' else
                             'Шаблоны СЗ' if kind == 'templates' else actions.DIRECTORIES[kind]['title'])
        self.previous_tab = 0
        self.tabs.currentChanged.connect(self.change_tab)
        lay.addWidget(self.tabs, 1)

    def current(self):
        return self.tabs.currentWidget()

    def show_tab(self, kind):
        if kind in self.tab_widgets:
            self.tabs.blockSignals(True)
            self.tabs.setCurrentWidget(self.tab_widgets[kind])
            self.tabs.blockSignals(False)
            self.previous_tab = self.tabs.currentIndex()

    def change_tab(self, index):
        old = self.tabs.widget(self.previous_tab)
        if isinstance(old, TemplatesTab) and old.has_unsaved_changes():
            if not old.may_discard():
                self.tabs.blockSignals(True)
                self.tabs.setCurrentIndex(self.previous_tab)
                self.tabs.blockSignals(False)
                return
            old.reset_form()
        self.previous_tab = index
        self.current().reload()

    def has_unsaved_changes(self):
        tab = self.current()
        return isinstance(tab, TemplatesTab) and tab.has_unsaved_changes()

    def discard_changes(self):
        self.tab_widgets['templates'].reset_form()

    def reload(self):
        self.current().reload()

    def on_external_change(self):
        tab = self.current()
        if isinstance(tab, SettingsTab):
            tab.on_external_change()
        else:
            tab.reload()


