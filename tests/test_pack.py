import contextlib
import io
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
import pack

EX = ROOT / 'assets' / 'examples'
WORD = EX / 'word' / 'example.docx'
EXCEL = EX / 'excel' / 'example.xlsx'


class Packing(unittest.TestCase):
    def test_roundtrip(self):
        for doc, order in [(WORD, ['27-01', '27-02', '03']), (EXCEL, ['03', '27-01', '27-02'])]:
            messages = io.StringIO()
            with contextlib.redirect_stdout(messages):
                data = pack.archive(pack.plan(doc))
            self.assertIn('敏感资料', messages.getvalue())
            with ZipFile(io.BytesIO(data)) as z:
                self.assertEqual(z.testzip(), None)
                self.assertEqual([s.split('/')[0].split('附件')[1] for s in z.namelist()], order)
                for info in z.infolist():
                    self.assertTrue(info.flag_bits & 2048)
                    self.assertEqual(len(Path(info.filename).parts), 2)
                    self.assertEqual(z.read(info), (doc.parent / Path(info.filename).name).read_bytes())

    def test_templates_stop(self):
        for ext in ['xlsx', 'docx']:
            path = ROOT / 'assets' / 'templates' / ('facts.' + ext)
            with self.assertRaises(ValueError):
                pack.parse(path.read_bytes(), path.suffix)

    def test_damaged_lists(self):
        for doc in (WORD, EXCEL):
            for a, b in [('文件名称', '文件'), ('原包已有', '本次打包 '), ('仅供对照', '其他'),
                         ('27-01<', '27-02<'), ('03_验收记录_v3.txt', '../a.txt'),
                         ('27-01_附件1.交接记录_v2.txt', '03_验收记录_v3.txt')]:
                buf = io.BytesIO()
                changed = False
                with ZipFile(doc) as z, ZipFile(buf, 'w') as target:
                    for name in z.namelist():
                        src = z.read(name)
                        alt = src.replace(a.encode(), b.encode())
                        changed |= src != alt
                        target.writestr(name, alt)
                self.assertTrue(changed)
                with self.assertRaises(ValueError):
                    pack.parse(buf.getvalue(), doc.suffix)

    def test_numeric_identifier(self):
        buf = io.BytesIO()
        with ZipFile(EXCEL) as z, ZipFile(buf, 'w') as target:
            for name in z.namelist():
                src = z.read(name)
                if name == 'xl/worksheets/sheet2.xml':
                    alt = src.replace(b't="str"><x:v>03</x:v>', b't="n"><x:v>3</x:v>')
                    self.assertNotEqual(alt, src)
                    src = alt
                target.writestr(name, src)
        with self.assertRaises(ValueError):
            pack.parse(buf.getvalue(), '.xlsx')

    def test_cli(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp).resolve() / 'case'
            shutil.copytree(WORD.parent, base)
            out = base / 'result.zip'
            command = [sys.executable, '-IB', str(ROOT/'tools/pack.py'), str(base / WORD.name)]
            preview = subprocess.check_output(command, text=True)
            self.assertFalse(out.exists())
            commit = command + ['--output', str(out), '--confirm', preview.split()[-1]]
            subprocess.run(commit, capture_output=True, check=True)
            saved = out.read_bytes()
            self.assertNotEqual(subprocess.run(commit, capture_output=True).returncode, 0)
            self.assertEqual(saved, out.read_bytes())
            new = base / 'other.zip'
            commit[-3] = str(new)
            item = base / '03_验收记录_v3.txt'
            item.write_text('变更后', encoding='utf-8')
            self.assertNotEqual(subprocess.run(commit, capture_output=True).returncode, 0)
            item.rename(base / '备用.txt')
            self.assertNotEqual(subprocess.run(command, capture_output=True).returncode, 0)
            item.symlink_to(base / '备用.txt')
            self.assertNotEqual(subprocess.run(command, capture_output=True).returncode, 0)
            self.assertFalse(new.exists())


if __name__ == '__main__':
    unittest.main()
