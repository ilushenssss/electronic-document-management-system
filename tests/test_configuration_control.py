"""Сохранение отметки конфигурационного контроля и перенос в Word."""
import tempfile
import unittest
import zipfile
from xml.etree import ElementTree as ET

from sz import actions, docx
from sz.store import Store
from test_core import seed, memo_data

NOTE = 'Для конфигурационного\nконтроля'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}


class ConfigurationControlTest(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.TemporaryDirectory()
        self.store = Store(self.root.name)
        self.store.open()
        seed(self.store)

    def tearDown(self):
        self.store.close()
        self.root.cleanup()

    def test_note_follows_topic_without_blank_and_has_word_line_break(self):
        memo = {'memo_date': '2026-03-05', 'topic_name': 'Закупка', 'configuration_control': 1}
        recipients = [{'head_position': 'Начальнику отдела кадров'}, {'head_position': 'Бухгалтерии'}]
        for preview in (False, True):
            blocks = docx.memo_blocks(memo, recipients, preview=preview)
            index = next(i for i, block in enumerate(blocks) if 'columns' in block)
            self.assertEqual(blocks[index - 2]['split'][0], '05 марта 2026 г.')
            self.assertEqual(blocks[index - 1], {'blank': True})
            left, right = blocks[index]['columns']
            self.assertEqual([b['text'] for b in left], ['Закупка', NOTE])
            self.assertEqual(right[0]['text'], 'Начальнику отдела кадров')
            self.assertTrue(right[1]['blank'])
            self.assertEqual(right[2]['text'], 'Бухгалтерии')
        document = ET.fromstring(docx.document_xml(memo, recipients))
        left, right = document.findall('w:body/w:tbl/w:tr/w:tc', NS)
        paragraphs = left.findall('w:p', NS)
        self.assertEqual(''.join(paragraphs[0].itertext()), 'Закупка')
        self.assertEqual([t.text for t in paragraphs[1].findall('.//w:t', NS)],
                         ['Для конфигурационного', 'контроля'])
        self.assertEqual(len(paragraphs[1].findall('.//w:br', NS)), 1)
        self.assertEqual(''.join(right.find('w:p', NS).itertext()), 'Начальнику отдела кадров')
        blocks = docx.memo_blocks({'topic_name': 'Закупка'}, [])
        left = next(b['columns'][0] for b in blocks if 'columns' in b)
        self.assertEqual([b['text'] for b in left], ['Закупка'])

    def test_creation_persistence_editing_and_updated_word(self):
        data = dict(memo_data(), configuration_control=True)
        memo_id, error = actions.create_memo(self.store, data, [1])
        self.assertIsNone(error)
        self.store.close()
        self.store.open()
        snapshot = actions.load_memo_for_edit(self.store, memo_id)
        self.assertEqual(snapshot['memo']['configuration_control'], 1)
        with zipfile.ZipFile(self.store.document_path(snapshot['memo']['file_path'])) as word:
            self.assertIn('Для конфигурационного', word.read('word/document.xml').decode('utf-8'))
        edited = dict(memo_data(), topic_id=-1, executor_id=-1, configuration_control=False)
        result = actions.update_memo(self.store, snapshot, snapshot['version'], edited, [-1])
        self.assertIsNone(result['document_error'])
        memo = self.store.one('SELECT * FROM memos WHERE id = ?', (memo_id,))
        self.assertEqual(memo['configuration_control'], 0)
        self.assertEqual(memo['reg_number'], snapshot['memo']['reg_number'])
        with zipfile.ZipFile(self.store.document_path(memo['file_path'])) as word:
            self.assertNotIn('Для конфигурационного', word.read('word/document.xml').decode('utf-8'))

    def test_legacy_call_without_field_preserves_saved_flag(self):
        memo_id, error = actions.create_memo(self.store, dict(memo_data(), configuration_control=True), [1])
        self.assertIsNone(error)
        snapshot = actions.load_memo_for_edit(self.store, memo_id)
        result = actions.update_memo(self.store, snapshot, snapshot['version'],
                                     dict(memo_data(), topic_id=-1, executor_id=-1), [-1])
        self.assertIsNone(result['document_error'])
        self.assertEqual(self.store.one('SELECT configuration_control FROM memos WHERE id = ?',
                                        (memo_id,))['configuration_control'], 1)

    def test_unchecked_default_does_not_add_note(self):
        memo_id, error = actions.create_memo(self.store, memo_data(), [1])
        self.assertIsNone(error)
        memo = self.store.one('SELECT * FROM memos WHERE id = ?', (memo_id,))
        self.assertEqual(memo['configuration_control'], 0)
        with zipfile.ZipFile(self.store.document_path(memo['file_path'])) as word:
            self.assertNotIn('Для конфигурационного', word.read('word/document.xml').decode('utf-8'))


if __name__ == '__main__':
    unittest.main()
