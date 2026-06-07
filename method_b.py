#!/usr/bin/env python3
"""
HWE-bench Bug Root Cause Localization — Docker-based Method B Simulation Bisection

Uses HWE-bench pre-built Docker images (ghcr.io/pku-liang) to run tests.
Each PR image contains the buggy code + Verilator toolchain + full environment.

Usage:
    # Pull images first:
    docker pull ghcr.io/pku-liang/lowrisc_m_ibex:pr-166
    docker tag ghcr.io/pku-liang/lowrisc_m_ibex:pr-166 hwebench/lowrisc_m_ibex:pr-166

    # Run:
    python3 method_b.py \\
        --dataset lowRISC__ibex.jsonl \\
        --output results.json \\
        --granularity medium \\
        --pr-list 166,176,475

Output:
    JSON with root_cause {files, signals, line_ranges} per PR.
"""

import argparse
import json
import os
import re
import subprocess
import sys
import time
from typing import List, Dict, Tuple, Optional, Set


# ============================================================
# Config
# ============================================================

RTL_EXTENSIONS = ('.sv', '.svh', '.v')
VERILOG_KEYWORDS = {
    'assign', 'always', 'always_comb', 'always_ff', 'posedge', 'negedge',
    'begin', 'end', 'if', 'else', 'case', 'endcase', 'default', 'unique',
    'input', 'output', 'inout', 'wire', 'reg', 'logic', 'module', 'endmodule',
    'signed', 'unsigned', 'generate', 'endgenerate', 'for', 'genvar',
    'parameter', 'localparam', 'function', 'endfunction', 'import', 'package',
}


# ============================================================
# CLI
# ============================================================

def parse_args():
    p = argparse.ArgumentParser(description='Method B: Docker-based Hunk Bisection')
    p.add_argument('--dataset', required=True, help='Path to HWE-bench JSONL dataset')
    p.add_argument('--output', default='results.json', help='Output JSON path')
    p.add_argument('--granularity', choices=['coarse', 'medium', 'fine'], default='medium',
                   help='Hunk splitting granularity (default: medium)')
    p.add_argument('--timeout', type=int, default=300, help='Simulation timeout per test (s)')
    p.add_argument('--max-iters', type=int, default=30, help='Max bisection iterations per PR')
    p.add_argument('--rtl-ext', default='.sv,.svh,.v', help='RTL file extensions')
    p.add_argument('--pr-list', default='', help='Comma-separated PR numbers (default: all)')
    p.add_argument('--image-prefix', default='hwebench/lowrisc_m_ibex',
                   help='Docker image prefix (default: hwebench/lowrisc_m_ibex)')
    p.add_argument('--no-pull', action='store_true',
                   help='Skip docker pull (assume images already cached)')
    p.add_argument('--local', action='store_true',
                   help='Use local Verilator + git instead of Docker')
    p.add_argument('--repo', default='',
                   help='Local repo path (required with --local)')
    p.add_argument('--home-prefix', default='/home/ibex',
                   help='Path prefix to replace in tb_script for local mode')
    return p.parse_args()


# ============================================================
# Hunk parsing
# ============================================================

def parse_hunks(fix_patch: str) -> List[dict]:
    hunks = []
    current_file, current_header, current_lines = None, None, []
    old_start = new_start = old_count = new_count = 0

    for line in fix_patch.split('\n'):
        if line.startswith('diff --git'):
            if current_header and current_lines:
                hunks.append(_make_hunk(current_file, current_header, current_lines,
                                        old_start, old_count, new_start, new_count))
            current_lines, current_header = [], None
            m = re.search(r'b/(\S+)', line)
            current_file = m.group(1) if m else None
        elif line.startswith('@@'):
            if current_header and current_lines:
                hunks.append(_make_hunk(current_file, current_header, current_lines,
                                        old_start, old_count, new_start, new_count))
            current_lines, current_header = [], line
            m = re.match(r'@@ -(\d+),?(\d*)\s*\+(\d+),?(\d*)\s*@@', line)
            if m:
                old_start = int(m.group(1))
                old_count = int(m.group(2)) if m.group(2) else 1
                new_start = int(m.group(3))
                new_count = int(m.group(4)) if m.group(4) else 1
        elif current_file is not None and current_header is not None:
            current_lines.append(line)

    if current_header and current_lines:
        hunks.append(_make_hunk(current_file, current_header, current_lines,
                                old_start, old_count, new_start, new_count))
    return hunks


def _make_hunk(file, header, lines, old_start, old_count, new_start, new_count):
    return {
        'file': file, 'header': header, 'lines': lines,
        'old_start': old_start, 'old_count': old_count,
        'new_start': new_start, 'new_count': new_count,
    }


def is_rtl_file(filepath: str, exts: tuple) -> bool:
    if not filepath.endswith(exts):
        return False
    skip_dirs = ('/dv/', '/tb/', '/test/', '/lint/', '/sim/')
    if any(d in filepath.lower() for d in skip_dirs):
        return False
    return True


# ============================================================
# Hunk granularity splitting
# ============================================================

def split_hunks(hunks: List[dict], granularity: str) -> List[dict]:
    if granularity == 'coarse':
        return hunks

    result = []
    for h in hunks:
        if granularity == 'fine':
            groups = _split_by_contiguous_change(h['lines'])
        else:
            changed = sum(1 for l in h['lines'] if l and l[0] in '+-')
            if changed > 10:
                groups = _split_by_contiguous_change(h['lines'])
            else:
                groups = [h['lines']]

        old_line = h['old_start']
        new_line = h['new_start']
        for group in groups:
            os_s, oc_s, ns_s, nc_s = _count_lines(group, old_line, new_line)
            result.append({
                'file': h['file'],
                'header': _make_header(group, os_s, oc_s, ns_s, nc_s),
                'lines': group,
                'old_start': os_s, 'old_count': oc_s,
                'new_start': ns_s, 'new_count': nc_s,
            })
            old_line += oc_s
            new_line += nc_s

    return result


def _split_by_contiguous_change(lines: List[str]) -> List[List[str]]:
    groups, current = [], []
    for i, l in enumerate(lines):
        prefix = l[0] if l else ' '
        if prefix in '+-':
            current.append(l)
        elif current:
            before = _get_context(lines, i, -3)
            after = _get_context(lines, i, 3)
            groups.append(before + current + after)
            current = []
    if current:
        groups.append(current)
    return groups if groups else [lines]


def _get_context(lines, pos, n):
    result, step = [], 1 if n > 0 else -1
    for i in range(pos, pos + n, step):
        if 0 <= i < len(lines) and lines[i] and lines[i][0] == ' ':
            result.append(lines[i])
    return list(reversed(result)) if n < 0 else result


def _count_lines(group, old_start, new_start):
    oc = sum(1 for l in group if l and l[0] in ' -')
    nc = sum(1 for l in group if l and l[0] in ' +')
    return old_start, oc, new_start, nc


def _make_header(group, os, oc, ns, nc):
    return f'@@ -{os},{oc} +{ns},{nc} @@'


# ============================================================
# Signal extraction
# ============================================================

def extract_signals_from_hunk(hunk: dict) -> Set[str]:
    signals = set()
    for line in hunk['lines']:
        if not line:
            continue
        if line[0] not in ' +-':
            continue
        stripped = line[1:]
        m = re.match(r'^\s*(?:assign\s+)?(\w+)\s*(?:\[[^\]]*\])?\s*(?:\s*[=<>])', stripped)
        if m and len(m.group(1)) >= 3 and m.group(1).lower() not in VERILOG_KEYWORDS:
            signals.add(m.group(1))
    return signals


# ============================================================
# Patch building
# ============================================================

def build_patch(hunks: List[dict]) -> str:
    if not hunks:
        return ''
    file_order, file_hunks = [], {}
    for h in hunks:
        f = h['file']
        if f not in file_hunks:
            file_hunks[f] = []
            file_order.append(f)
        file_hunks[f].append(h)
    parts = []
    for f in file_order:
        parts.append(f'diff --git a/{f} b/{f}\n--- a/{f}\n+++ b/{f}')
        for h in file_hunks[f]:
            parts.append(h['header'])
            parts.append('\n'.join(h['lines']))
    return '\n'.join(parts)


# ============================================================
# Local Verilator tester (--local mode)
# ============================================================

def _run_bash(cmd: str, timeout: int) -> Tuple[int, str, str]:
    r = subprocess.run(['bash', '-c', cmd], capture_output=True,
                       text=True, timeout=timeout,
                       env={**os.environ, 'LC_ALL': 'C'})
    return r.returncode, r.stdout, r.stderr


class LocalTester:
    """Runs tb_script with local Verilator + git repo."""

    def __init__(self, pr_number: int, tb_script: str, repo_path: str,
                 home_prefix: str, timeout: int):
        self.pr = pr_number
        self.repo = repo_path
        self.timeout = timeout
        self._tb = tb_script.replace(home_prefix, repo_path)

    def setup(self) -> bool:
        return True  # caller handles git checkout

    def setup_git(self, base_sha: str) -> bool:
        rc, _, _ = _run_bash(
            f'cd {self.repo} && git checkout -f --detach {base_sha}', timeout=30
        )
        if rc != 0:
            rc2, _, _ = _run_bash(
                f'cd {self.repo} && git fetch --depth=1 origin {base_sha} && '
                f'git checkout -f --detach FETCH_HEAD', timeout=180
            )
            if rc2 != 0:
                return False
        sp = f'/tmp/pr{self.pr}_tb.sh'
        with open(sp, 'w') as f:
            f.write(self._tb)
        os.chmod(sp, 0o755)
        return True

    def run(self, patch_content: str) -> Optional[str]:
        pp = f'/tmp/pr{self.pr}_patch.diff'
        sp = f'/tmp/pr{self.pr}_tb.sh'
        with open(pp, 'w') as f:
            f.write(patch_content)
        rc, out, err = _run_bash(
            f'cd {self.repo} && git checkout -f -- . && '
            f'git apply {pp} && timeout {self.timeout} bash {sp}',
            timeout=self.timeout + 60
        )
        m = re.search(r'TEST:\s*\S+\s*\.\.\.\s*(\w+)', out + err)
        return m.group(1).strip() if m else ('PASS' if rc == 0 else 'FAIL')


# ============================================================
# Docker-based tester
# ============================================================

class DockerTester:
    """Runs tb_script inside a HWE-bench Docker container."""

    def __init__(self, pr_number: int, tb_script: str, image_name: str,
                 timeout: int, pull: bool = True):
        self.pr = pr_number
        self.tb = tb_script
        self.image = f'{image_name}:pr-{pr_number}'
        self.timeout = timeout
        self._pull = pull
        self._pulled = False

    def _docker(self, args: str, timeout: int = None) -> Tuple[int, str, str]:
        cmd = f'docker {args}'
        t = timeout or self.timeout
        try:
            r = subprocess.run(cmd, shell=True, capture_output=True,
                               text=True, timeout=t,
                               env={**os.environ, 'LC_ALL': 'C'})
            return r.returncode, r.stdout, r.stderr
        except subprocess.TimeoutExpired:
            return -1, '', 'TIMEOUT'

    def _ensure_image(self) -> bool:
        if self._pulled:
            return True

        # Check if image exists locally
        rc, out, _ = self._docker(f'images -q {self.image}', timeout=10)
        if rc == 0 and out.strip():
            self._pulled = True
            return True

        if not self._pull:
            return False

        print(f'    pulling {self.image} ... ', end='', flush=True)
        rc, _, err = self._docker(f'pull {self.image}', timeout=600)
        if rc == 0:
            self._pulled = True
            print('OK')
            return True
        print(f'FAIL: {err[:80]}')
        return False

    def setup(self) -> bool:
        return self._ensure_image()

    def run(self, patch_content: str) -> Optional[str]:
        """Apply patch in container, run tb_script, return PASS/FAIL."""
        import tempfile

        # Write files to temp dir
        tmp = tempfile.mkdtemp(prefix=f'mb_pr{self.pr}_')
        tb_path = os.path.join(tmp, 'tb_script.sh')
        patch_path = os.path.join(tmp, 'patch.diff')

        with open(tb_path, 'w') as f:
            f.write(self.tb)
        with open(patch_path, 'w') as f:
            f.write(patch_content)

        try:
            # Start container
            rc, cid, _ = self._docker(
                f'run -d --rm {self.image} sleep infinity', timeout=20
            )
            if rc != 0:
                return None
            cid = cid.strip()

            # Copy files in
            self._docker(f'cp {tb_path} {cid}:/home/ibex/tb_script.sh', timeout=10)
            self._docker(f'cp {patch_path} {cid}:/home/ibex/patch.diff', timeout=10)

            # Run test
            rc, stdout, stderr = self._docker(
                f'exec {cid} bash -c "'
                f'cd /home/ibex && '
                f'git checkout -- . 2>/dev/null; '
                f'git apply patch.diff && '
                f'bash tb_script.sh"'
            )

            # Stop container
            self._docker(f'stop {cid}', timeout=10)

            combined = stdout + stderr
            m = re.search(r'TEST:\s*\S+\s*\.\.\.\s*(\w+)', combined)
            if m:
                return m.group(1).strip()
            return 'PASS' if rc == 0 else 'FAIL'

        finally:
            # Cleanup temp files
            import shutil
            shutil.rmtree(tmp, ignore_errors=True)


# ============================================================
# Bisection
# ============================================================

def bisect(tester: DockerTester, hunks: List[dict], max_iters: int) -> dict:
    n = len(hunks)
    result = {'essential': [], 'nonessential': [], 'iterations': 0, 'error': None}

    full = build_patch(hunks)
    if tester.run(full) != 'PASS':
        result['error'] = 'Full patch did not PASS'
        return result
    if tester.run('') != 'FAIL':
        result['error'] = 'Empty patch did not FAIL'
        return result
    result['iterations'] = 2

    essential, nonessential = set(), set()
    candidates = list(range(n))

    while len(candidates) > 3 and result['iterations'] < max_iters:
        mid = len(candidates) // 2
        exclude, keep = candidates[:mid], candidates[mid:]
        patch = build_patch([hunks[i] for i in sorted(essential | set(keep))])
        result['iterations'] += 1
        if tester.run(patch) == 'PASS':
            nonessential.update(exclude)
            candidates = keep
        else:
            candidates = exclude

    for idx in candidates:
        if idx in essential or idx in nonessential:
            continue
        if result['iterations'] >= max_iters:
            break
        others = [i for i in range(n) if i != idx]
        patch = build_patch([hunks[i] for i in others])
        result['iterations'] += 1
        if tester.run(patch) == 'PASS':
            nonessential.add(idx)
        else:
            essential.add(idx)

    result['essential'] = sorted(essential)
    result['nonessential'] = sorted(nonessential)
    return result


# ============================================================
# Main
# ============================================================

def process_pr(pr: dict, args) -> dict:
    pr_num = pr['number']
    rtl_exts = tuple(args.rtl_ext.split(','))

    hunks = parse_hunks(pr['fix_patch'])
    rtl_hunks = [h for h in hunks if is_rtl_file(h['file'], rtl_exts)]
    if not rtl_hunks:
        return {'status': 'NO_RTL_HUNKS', 'error': 'No RTL hunks'}

    split = split_hunks(rtl_hunks, args.granularity)

    # Choose tester: local or Docker
    if args.local:
        if not args.repo:
            return {'status': 'CONFIG_ERROR', 'error': '--repo required with --local'}
        tester = LocalTester(pr_num, pr['tb_script'], args.repo,
                             args.home_prefix, args.timeout)
        if not tester.setup_git(pr['base']['sha']):
            return {'status': 'SETUP_FAILED', 'error': f'Cannot checkout {pr["base"]["sha"][:12]}'}
    else:
        tester = DockerTester(pr_num, pr['tb_script'], args.image_prefix,
                              args.timeout, pull=not args.no_pull)
        if not tester.setup():
            return {'status': 'SETUP_FAILED', 'error': 'Cannot pull Docker image'}

    br = bisect(tester, split, args.max_iters)
    if br.get('error'):
        return {'status': 'BISECT_ERROR', 'error': br['error']}

    essential_hunks = [split[i] for i in br['essential']]
    files = sorted(set(h['file'] for h in essential_hunks))
    signals = set()
    line_ranges = []
    for h in essential_hunks:
        signals.update(extract_signals_from_hunk(h))
        line_ranges.append([h['old_start'], h['old_start'] + h['old_count'] - 1])

    return {
        'status': 'SUCCESS',
        'root_cause': {
            'files': files,
            'signals': sorted(signals),
            'line_ranges': line_ranges,
        },
        'iterations': br['iterations'],
    }


def main():
    args = parse_args()
    target_list = [int(x) for x in args.pr_list.split(',') if x.strip()] if args.pr_list else None

    prs = []
    with open(args.dataset, 'r', encoding='utf-8') as f:
        for line in f:
            if not line.strip():
                continue
            r = json.loads(line)
            if target_list and r['number'] not in target_list:
                continue
            prs.append(r)

    mode = 'local' if args.local else 'docker'
    print(f'Loaded {len(prs)} PRs | mode={mode} | granularity={args.granularity} | '
          f'timeout={args.timeout}s')

    output = {}
    for i, pr in enumerate(prs):
        pr_num = pr['number']
        print(f'\n[{i+1}/{len(prs)}] PR-{pr_num}: {pr.get("title", "")[:80]}')

        hunks = parse_hunks(pr['fix_patch'])
        rtl_exts = tuple(args.rtl_ext.split(','))
        rtl_hunks = [h for h in hunks if is_rtl_file(h['file'], rtl_exts)]
        split_h = split_hunks(rtl_hunks, args.granularity)
        print(f'  RTL hunks: {len(rtl_hunks)} -> {len(split_h)} ({args.granularity})')

        r = process_pr(pr, args)
        if r['status'] == 'SUCCESS':
            rc = r['root_cause']
            output[str(pr_num)] = rc
            print(f'  OK: {len(rc["files"])} files, {len(rc["signals"])} signals, '
                  f'{len(rc["line_ranges"])} ranges, {r["iterations"]} iters')
        else:
            print(f'  {r["status"]}: {r.get("error", "")}')

    print(f'\nDone: {len(output)}/{len(prs)} PRs successful')

    with open(args.output, 'w', encoding='utf-8') as f:
        json.dump(output, f, indent=2, ensure_ascii=False)
    print(f'Written to {args.output}')


if __name__ == '__main__':
    main()
