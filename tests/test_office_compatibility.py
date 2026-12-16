import json
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import word_pagination as pagination


class OfficeCompatibilityTests(unittest.TestCase):
    def run_mocked_office(self, config_path, report, content=b'partial'):
        config = json.loads(Path(config_path).read_text(encoding='utf-8-sig'))
        Path(config['document']).write_bytes(content)
        Path(config['result']).write_text(json.dumps(report, ensure_ascii=False), encoding='utf-8-sig')
        # Deliberately supply legacy console bytes: structured UTF-8 must win.
        return SimpleNamespace(returncode=int('error' in report), stderr='类型转换错误'.encode('gbk'), stdout=b'')

    def test_wps_cast_failure_retries_word_from_original_copy(self):
        attempts = []
        def run(command, **kwargs):
            config = json.loads(Path(command[-1]).read_text(encoding='utf-8-sig'))
            attempts.append(config['engine'])
            self.assertEqual(Path(config['document']).read_bytes(), b'original')
            if len(attempts) == 1:
                report = {'error':'Specified cast is not valid.', 'stage':'优化附录分页',
                          'engine':'kwps.Application', 'line':68, 'bookmark':'article'}
            else:
                report = {'engine':'Word.Application', 'pages':{'article':218},
                          'physical':{'article':226}, 'total':240, 'changed':True}
            return self.run_mocked_office(command[-1], report, b'complete' if len(attempts)>1 else b'partial')
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)/'test.docx'; path.write_bytes(b'original')
            with patch.object(pagination.subprocess, 'run', side_effect=run):
                result = pagination.inspect_document(path, ['article'])
            self.assertEqual(attempts, [None, 'Word.Application'])
            self.assertEqual(result['pages']['article'], 218)
            self.assertEqual(path.read_bytes(), b'complete')

    def test_regular_validation_failure_does_not_fallback_or_modify_input(self):
        report = {'error':'缺少分页书签：文章', 'stage':'读取最终页码',
                  'engine':'kwps.Application', 'line':150, 'bookmark':'article'}
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)/'test.docx'; path.write_bytes(b'original')
            with patch.object(pagination.subprocess, 'run', side_effect=lambda cmd, **kw:self.run_mocked_office(cmd[-1], report)) as run:
                with self.assertRaisesRegex(RuntimeError, '读取最终页码.*缺少分页书签：文章'):
                    pagination.inspect_document(path, ['article'])
                self.assertEqual(run.call_count, 1)
            self.assertEqual(path.read_bytes(), b'original')

    def test_both_engines_fail_keep_original_and_report_both_reasons(self):
        attempts = []
        def run(command, **kwargs):
            config = json.loads(Path(command[-1]).read_text(encoding='utf-8-sig'))
            attempts.append(config['engine'])
            return self.run_mocked_office(command[-1], {
                'error':'Specified cast is not valid.' if len(attempts)==1 else '无法打开文档',
                'stage':'优化附录分页', 'engine':'kwps.Application' if len(attempts)==1 else 'Word.Application', 'line':65})
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)/'test.docx'; path.write_bytes(b'original')
            with patch.object(pagination.subprocess, 'run', side_effect=run):
                with self.assertRaisesRegex(RuntimeError, 'Specified cast.*备用校验.*无法打开文档'):
                    pagination.inspect_document(path, ['article'])
            self.assertEqual(path.read_bytes(), b'original')

    def test_worker_error_output_is_utf8_on_windows(self):
        missing = Path(tempfile.gettempdir())/'不存在的排版校验配置.json'
        worker = Path(__file__).resolve().parents[1]/'word_worker.py'
        result = subprocess.run([sys.executable, '-B', str(worker), str(missing)], capture_output=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn('不存在的排版校验配置.json', result.stderr.decode('utf-8'))
