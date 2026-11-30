"""check_form_twins.py - every UserForm in a repo has its layout twin, and they change together.

Version: 1.0
Author : Abdallah Ali

A form's .frx cannot be compared: two exports of an unchanged form differ in
4 to 192 bytes (lab D:\\Tools\\Claude\\26-11-26 frx diff stamp vs controls\\).
Its layout twin, <form>.layout.txt beside it (written by
Export-FormManifest.ps1), is what reviews and builds read instead. This check
keeps the two together:

  always       every <form>.frx in a checked folder has <form>.layout.txt,
               every twin has its .frx, and a twin's first line names its form
  with --base  every .frx the change adds or modifies (git diff <base>...HEAD)
               has its twin added or modified in the same change

Usage:
    python check_form_twins.py --dir . [--dir Pending] [--base origin/main]

--dir names a folder (relative to the repo root, not searched below it) whose
forms are checked; give one per folder. Exit code 0 when clean, 1 with a line
per problem. The master copy is VBA-Utilities scripts/; each repo's CI runs a
copy.

Change Log:
  v1.0 - 26-11-26
      * Original version.
"""
import argparse
import os
import subprocess
import sys

TWIN = '.layout.txt'


def git(*args):
    p = subprocess.run(['git'] + list(args), capture_output=True, text=True)
    if p.returncode:
        raise SystemExit('git %s failed: %s' % (' '.join(args), p.stderr.strip()))
    return p.stdout


def norm(d):
    d = d.replace('\\', '/').strip('/')
    return '' if d in ('', '.') else d


def folder_of(path):
    return norm(os.path.dirname(path))


def check_static(dirs):
    problems = []
    for d in dirs:
        root = d or '.'
        if not os.path.isdir(root):
            problems.append('%s: no such folder' % root)
            continue
        names = os.listdir(root)
        frx = {n[:-4] for n in names if n.lower().endswith('.frx')}
        twins = {n[:-len(TWIN)] for n in names if n.lower().endswith(TWIN)}
        for f in sorted(frx - twins):
            problems.append('%s: %s.frx has no layout twin %s%s'
                            % (root, f, f, TWIN))
        for f in sorted(twins - frx):
            problems.append('%s: %s%s has no %s.frx (delete the twin with its form)'
                            % (root, f, TWIN, f))
        for f in sorted(frx & twins):
            with open(os.path.join(root, f + TWIN), encoding='utf-8-sig') as h:
                first = h.readline()
            if first.split(' ', 1)[0].strip() != f:
                problems.append('%s: %s%s does not start with the form name %s'
                                % (root, f, TWIN, f))
    return problems


def check_diff(dirs, base):
    """Each .frx added or modified since the merge base has its twin added or modified."""
    changed = set()
    frx = []
    for row in git('diff', '--name-status', '-M', '%s...HEAD' % base).splitlines():
        parts = row.split('\t')
        status, path = parts[0][0], parts[-1]   # a rename's new path is last
        if status == 'D':
            continue
        changed.add(path)
        if path.lower().endswith('.frx') and folder_of(path) in dirs:
            frx.append(path)
    problems = []
    for p in sorted(frx):
        twin = p[:-4] + TWIN
        if twin not in changed:
            problems.append('%s changed but its twin %s did not: regenerate it with '
                            'Export-FormManifest.ps1 -Form %s, or, if the form\'s design '
                            'did not change, restore the .frx (git checkout %s -- %s)'
                            % (p, os.path.basename(twin), os.path.basename(p)[:-4], base, p))
    return problems


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--dir', action='append', required=True,
                    help='folder holding forms, relative to the repo root; repeat for more')
    ap.add_argument('--base', help='compare HEAD with this ref (merge base): a changed .frx needs its twin changed')
    a = ap.parse_args(argv)
    os.chdir(git('rev-parse', '--show-toplevel').strip())
    dirs = [norm(d) for d in a.dir]
    problems = check_static(dirs)
    if a.base:
        problems += check_diff(dirs, a.base)
    for p in problems:
        print('FAIL ' + p)
    print('%d problem(s); folders: %s%s' % (len(problems), ', '.join(d or '.' for d in dirs),
                                          '; against ' + a.base if a.base else ''))
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
