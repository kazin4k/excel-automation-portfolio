import csv
import hashlib
import pathlib
import subprocess
import sys
import tempfile
import unittest

SCRIPT = pathlib.Path(__file__).with_name('sort_files.py').resolve()

class DemoTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.base = pathlib.Path(self.temp.name)
        self.source = self.base/'input'
        self.source.mkdir()
        (self.source/'Data.CSV').write_bytes(b'a,b\n1,2')
        (self.source/'notes.txt').write_bytes(b'Hello')
        (self.source/'Picture.JPG').write_bytes(b'fixture')
        self.dest = self.base/'output'

    def tearDown(self):
        self.temp.cleanup()

    def run_cli(self, *args, dest=None):
        return subprocess.run([sys.executable,str(SCRIPT),str(self.source),str(dest or self.dest),*args],capture_output=True,encoding='utf-8')

    def test_preview_does_not_write(self):
        r = self.run_cli('--prefix','demo')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertIn('tables/demo_001.csv',r.stdout)
        self.assertFalse(self.dest.exists())

    def test_apply_copies_exact_bytes_and_preserves_input(self):
        before = {p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in self.source.iterdir()}
        r = self.run_cli('--prefix','demo','--apply')
        self.assertEqual(r.returncode,0,r.stderr)
        rows = list(csv.reader(r.stdout.splitlines()))[1:]
        self.assertEqual(len(rows),3)
        for original,target in rows:
            self.assertEqual(hashlib.sha256((self.dest/target).read_bytes()).hexdigest(),before[original])
        self.assertEqual(before,{p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in self.source.iterdir()})

    def test_existing_destination_rejected(self):
        self.dest.mkdir()
        marker=self.dest/'keep.txt'
        marker.write_text('keep')
        r=self.run_cli('--apply')
        self.assertNotEqual(r.returncode,0)
        self.assertEqual(marker.read_text(),'keep')

    def test_invalid_prefix_traversal_rejected(self):
        r=self.run_cli('--prefix','../oops','--apply')
        self.assertNotEqual(r.returncode,0)
        self.assertFalse(self.dest.exists())

    def test_nested_destination_rejected(self):
        r=self.run_cli('--apply',dest=self.source/'inside')
        self.assertNotEqual(r.returncode,0)
        self.assertFalse((self.source/'inside').exists())

    def test_skips_symlink_and_nested_directory(self):
        try:
            (self.source/'link.txt').symlink_to(self.source/'notes.txt')
        except OSError:
            self.skipTest('Creating symlink is unavailable')
        (self.source/'subdir').mkdir()
        r=self.run_cli('--apply')
        self.assertEqual(r.returncode,0,r.stderr)
        self.assertIn('link.txt',r.stderr)
        self.assertIn('subdir',r.stderr)
        self.assertEqual(len(list(self.dest.rglob('*.*'))),3)

    def test_file_limit(self):
        for i in range(498):
            (self.source/f'x{i}.txt').touch()
        r=self.run_cli('--apply')
        self.assertNotEqual(r.returncode,0)
        self.assertFalse(self.dest.exists())

if __name__ == '__main__':
    unittest.main()
