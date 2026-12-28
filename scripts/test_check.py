"""Smoke tests for the Python helpers. Run after building examples/coffee.json."""
import json
import os
import re
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

import check
import render

SCRIPTS = Path(__file__).resolve().parent


class Helpers(unittest.TestCase):
    def cli(self, script, *args):
        # Test the no-dependency path even on a developer's fully equipped machine.
        return subprocess.run([sys.executable, '-S', '-X', 'utf8', SCRIPTS / script, *args],
                              env={**os.environ, 'PYTHONPATH': ''},
                              capture_output=True, encoding='utf-8', timeout=30)

    def test_missing_pdf_dependency(self):
        result = self.cli('check.py', self.folder, '--pdf', 'not-needed.pdf')
        self.assertNotEqual(result.returncode, 0)
        self.assertIn('python -m pip install PyMuPDF', result.stderr)
        self.assertNotIn('Traceback', result.stderr)

    def test_invalid_reference(self):
        with tempfile.TemporaryDirectory() as temp:
            for filename in ('example.txt', 'example.pptx'):
                bad = Path(temp) / filename
                bad.write_bytes(b'not a presentation')
                result = self.cli('profile.py', bad)
                self.assertNotEqual(result.returncode, 0)
                self.assertEqual(len(result.stderr.strip().splitlines()), 1)
                self.assertIn('无法读取参考稿', result.stderr)

    def test_unicode_profile(self):
        with tempfile.TemporaryDirectory() as temp:
            src = Path(temp) / '中文 字体.pptx'
            with zipfile.ZipFile(self.folder / 'deck.pptx') as original, zipfile.ZipFile(src, 'w') as out:
                for name in original.namelist():
                    body = original.read(name)
                    if name.startswith('ppt/slides/slide') and name.endswith('.xml'):
                        body = re.sub(rb'typeface="[^"]+"', 'typeface="微软雅黑"'.encode(), body)
                    out.writestr(name, body)
            result = self.cli('profile.py', src)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn('微软雅黑', result.stdout)
            self.assertEqual(len(json.loads(result.stdout)['pages']), 6)

    def test_duplicate_ticks(self):
        def axis(labels):
            return [(52, 30*i, 78, 30*i+10, t) for i, t in enumerate(labels)]
        ticks = axis(['1.24','1.245','1.25','1.255','1.26'])
        self.assertEqual(check.duplicate_ticks(ticks,46,540), [])
        ticks += [(230,35,270,50,'1.24')]
        self.assertEqual(check.duplicate_ticks(ticks,46,540), [])
        self.assertEqual(check.duplicate_ticks(axis(['1.24','1.25','1.25','1.26']),46,540), ['1.25'])

    def test_custom_libreoffice(self):
        with tempfile.TemporaryDirectory() as temp:
            exe = Path(temp) / 'custom soffice.com'
            exe.touch()
            with patch.dict(os.environ, {'SLIDEWEAVE_SOFFICE':str(exe)}):
                self.assertEqual(render.find_soffice(), str(exe.resolve()))
                with self.assertRaisesRegex(ValueError, '--soffice'):
                    render.find_soffice(Path(temp) / 'missing.exe')

    def test_windows_fallback(self):
        with patch.object(render.sys, 'platform', 'win32'), \
             patch.dict(os.environ, {'SLIDEWEAVE_SOFFICE':''}), \
             patch.object(render, 'export_pdf', side_effect=[OSError('test'), 'preview.pdf']) as export, \
             patch('builtins.print'):
            self.assertEqual(render.render(Path('deck.pptx'), 'auto'), 'preview.pdf')
            self.assertEqual([c.args[1] for c in export.call_args_list], ['powerpoint','libreoffice'])


if __name__ == '__main__':
    Helpers.folder = Path(sys.argv.pop(1) if len(sys.argv)>1 else 'demo-01').resolve()
    unittest.main()
