"""Tests for check_form_twins.py, in a throw-away git repo.

Run: python scripts/test_check_form_twins.py
"""
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import check_form_twins as cft  # noqa: E402


def git(d, *args):
    subprocess.run(['git', '-C', d] + list(args), check=True, capture_output=True)


class Twins(unittest.TestCase):
    def setUp(self):
        self.old = os.getcwd()
        self.d = tempfile.mkdtemp()
        git(self.d, 'init', '-q', '-b', 'main')
        git(self.d, 'config', 'user.email', 't@example.com')
        git(self.d, 'config', 'user.name', 't')
        self.write('frmA.frm', 'x')
        self.write('frmA.frx', 'bytes1')
        self.write('frmA' + cft.TWIN, 'frmA  [W 1] [H 1]\n    btnOK\n')
        self.commit('base')
        git(self.d, 'branch', 'base')

    def tearDown(self):
        os.chdir(self.old)
        shutil.rmtree(self.d, ignore_errors=True)

    def write(self, name, text):
        p = os.path.join(self.d, name)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, 'w', encoding='utf-8') as f:
            f.write(text)

    def commit(self, msg):
        git(self.d, 'add', '-A')
        git(self.d, 'commit', '-q', '-m', msg)

    def run_check(self, *args):
        os.chdir(self.d)
        return cft.main(list(args))

    def test_clean(self):
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 0)

    def test_frx_without_twin_change_fails(self):
        self.write('frmA.frx', 'bytes2')
        self.commit('noise')
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 1)

    def test_frx_with_twin_change_passes(self):
        self.write('frmA.frx', 'bytes2')
        self.write('frmA' + cft.TWIN, 'frmA  [W 1] [H 1]\n    btnOK\n    btnNew\n')
        self.commit('control added')
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 0)

    def test_new_form_needs_twin(self):
        self.write('frmB.frm', 'x')
        self.write('frmB.frx', 'b')
        self.commit('new form')
        self.assertEqual(self.run_check('--dir', '.'), 1)
        self.write('frmB' + cft.TWIN, 'frmB  [W 1] [H 1]\n    (no controls)\n')
        self.commit('twin')
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 0)

    def test_twin_without_form_fails(self):
        os.remove(os.path.join(self.d, 'frmA.frx'))
        os.remove(os.path.join(self.d, 'frmA.frm'))
        self.commit('form deleted, twin left')
        self.assertEqual(self.run_check('--dir', '.'), 1)

    def test_twin_names_wrong_form_fails(self):
        self.write('frmA' + cft.TWIN, 'frmZ  [W 1] [H 1]\n')
        self.commit('wrong')
        self.assertEqual(self.run_check('--dir', '.'), 1)

    def test_folder_not_checked_is_ignored(self):
        self.write('Old/frmOld.frm', 'x')
        self.write('Old/frmOld.frx', 'b')
        self.commit('archived form')
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 0)
        self.assertEqual(self.run_check('--dir', '.', '--dir', 'Old'), 1)

    def test_twin_only_change_passes(self):
        self.write('frmA' + cft.TWIN, 'frmA  [W 2] [H 1]\n    btnOK\n')
        self.commit('regenerated')
        self.assertEqual(self.run_check('--dir', '.', '--base', 'base'), 0)


if __name__ == '__main__':
    unittest.main()
