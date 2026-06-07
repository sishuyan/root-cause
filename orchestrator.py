"""
HWE-bench 根因标注框架 — Orchestrator
Step 0: 特征提取
Step 1: 路由分类
"""

import json
import re
import os
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple

# Optional Excel support
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ============================================================
# Data Classes
# ============================================================

@dataclass
class Hunk:
    file: str
    header: str
    lines: List[str]
    line_start_old: int  # buggy code line number
    line_count_old: int
    line_start_new: int  # fixed code line number
    line_count_new: int

    def get_added_lines(self) -> List[str]:
        return [l[1:] for l in self.lines if l.startswith('+') and not l.startswith('+++')]

    def get_removed_lines(self) -> List[str]:
        return [l[1:] for l in self.lines if l.startswith('-') and not l.startswith('---')]

    def get_context_lines(self) -> List[str]:
        return [l[1:] for l in self.lines if l.startswith(' ')]

    @property
    def text(self) -> str:
        return '\n'.join(self.lines)

    @property
    def added_text(self) -> str:
        return '\n'.join(self.get_added_lines())

    @property
    def removed_text(self) -> str:
        return '\n'.join(self.get_removed_lines())


@dataclass
class PRFeatures:
    pr_number: int
    pr_title: str
    org: str
    repo: str

    # From PR_meta
    fix_rtl_files: List[str] = field(default_factory=list)
    fix_rtl_file_count: int = 0
    total_modified_files: int = 0

    # From test
    test_dut_modules: List[str] = field(default_factory=list)
    test_probe_signals: List[str] = field(default_factory=list)
    test_is_full_chip: bool = False
    test_has_hierarchical_probe: bool = False

    # From fix_patch
    all_hunks: List[Hunk] = field(default_factory=list)
    rtl_hunks: List[Hunk] = field(default_factory=list)

    # Cross features
    probe_in_fix: bool = False
    probe_in_fix_signals: List[str] = field(default_factory=list)
    probe_assigned_in_fix: bool = False        # probe signal has an ASSIGNMENT in fix_patch (not just usage)
    probe_assigned_in_fix_signals: List[str] = field(default_factory=list)
    dut_matches_fix: bool = False
    dut_matched_files: List[str] = field(default_factory=list)
    fix_files_matching_dut: List[str] = field(default_factory=list)

    # Routing result
    route_method: str = ''
    route_reason: str = ''
    route_params: Dict = field(default_factory=dict)
    route_confidence: str = ''  # HIGH / MEDIUM / LOW / EXCLUDE


# ============================================================
# Constants
# ============================================================

RTL_EXTENSIONS = ('.sv', '.svh', '.v', '.scala')
FULL_CHIP_DUTS = {
    'ibex_core', 'ibex_core_tracer', 'ibex_top', 'ibex_top_tracing',
    'cva6', 'cva6_tb_wrapper', 'ariane', 'ariane_testharness',
    'rocket', 'Rocket', 'TestHarness', 'chiptop',
    'ibex_simple_system', 'Vibex_simple_system',
    # Note: 'tb' is intentionally NOT in this list — it's a generic testbench top,
    # not a full-chip indicator. We use additional heuristics instead.
}
NON_SIGNAL_PROBES = {
    'eval', 'clk_i', 'clk', 'rst_ni', 'rst_n', 'clk_i', 'test_en_i',
    'done_o', 'exit_code_o', 'test_done_o', 'test_passed_o',
    'final', 'gotFinish',
}

# ============================================================
# Step 0: Feature Extraction
# ============================================================

def parse_hunks(fix_patch: str) -> List[Hunk]:
    """Parse unified diff into Hunk objects."""
    hunks = []
    current_file = None
    current_header = None
    current_lines = []
    old_start = new_start = old_count = new_count = 0

    for line in fix_patch.split('\n'):
        if line.startswith('diff --git'):
            # Save previous hunk
            if current_header and current_lines:
                hunks.append(Hunk(
                    file=current_file,
                    header=current_header,
                    lines=current_lines,
                    line_start_old=old_start,
                    line_count_old=old_count,
                    line_start_new=new_start,
                    line_count_new=new_count,
                ))
            current_lines = []
            current_header = None
            # Extract file name
            m = re.search(r'b/(\S+)', line)
            current_file = m.group(1) if m else None

        elif line.startswith('@@'):
            # Save previous hunk
            if current_header and current_lines:
                hunks.append(Hunk(
                    file=current_file,
                    header=current_header,
                    lines=current_lines,
                    line_start_old=old_start,
                    line_count_old=old_count,
                    line_start_new=new_start,
                    line_count_new=new_count,
                ))
            current_lines = []
            current_header = line
            m = re.match(r'@@ -(\d+),?(\d*)\s*\+(\d+),?(\d*)\s*@@', line)
            if m:
                old_start = int(m.group(1))
                old_count = int(m.group(2)) if m.group(2) else 1
                new_start = int(m.group(3))
                new_count = int(m.group(4)) if m.group(4) else 1

        elif current_file and current_header is not None:
            current_lines.append(line)

    # Save last hunk
    if current_header and current_lines:
        hunks.append(Hunk(
            file=current_file,
            header=current_header,
            lines=current_lines,
            line_start_old=old_start,
            line_count_old=old_count,
            line_start_new=new_start,
            line_count_new=new_count,
        ))

    return hunks


def is_rtl_file(filepath: str) -> bool:
    """Check if a file is a design RTL file (not test/doc)."""
    if not filepath.endswith(RTL_EXTENSIONS):
        return False
    # Exclude test/dv files
    if any(part in filepath.lower() for part in ['/dv/', '/tb/', '/test/', 'test_',
                                                   '_tb.', '_test.', 'tb.sv',
                                                   'riscv_compliance', 'lint/']):
        return False
    # Exclude verification IP
    if any(part in filepath.lower() for part in ['uvm_', 'dv_', 'assert', 'sim/']):
        return False
    return True


def extract_top_modules(tb_script: str) -> List[str]:
    """Extract DUT module names from test script."""
    modules = []

    # 1. From verilator --top-module
    for m in re.finditer(r'--top-module\s+(\S+)', tb_script):
        mod = m.group(1).strip('"\'')
        if mod and mod not in modules and mod != 'tb':  # 'tb' is generic
            modules.append(mod)

    # 2. From iverilog command
    for m in re.finditer(r'iverilog\s.*?-o\s+\S+\s+.*?rtl/(\w+)\.sv', tb_script):
        mod = m.group(1)
        if mod and mod not in modules:
            modules.append(mod)

    # 3. From SystemVerilog module instantiation in testbench source
    #    Pattern: module_name dut ( or module_name #(  (inside the TB)
    #    Look for known ibex module names
    ibex_modules = re.findall(
        r'\b(ibex_\w+)\s+(?:#\(|\w+\s*\()',
        tb_script
    )
    for mod in ibex_modules:
        if mod not in modules:
            modules.append(mod)

    # 4. From C++ include: #include "Vmodule_name.h" (Verilator generated)
    for m in re.finditer(r'#include\s+"V(\w+)\.h"', tb_script):
        mod = m.group(1)
        if mod and mod not in modules and not mod.startswith('tb'):
            modules.append(mod)

    return modules


# Minimum signal name length — filters out extraction artifacts like 'd', 'r'
MIN_SIGNAL_NAME_LEN = 3


def extract_probe_signals(tb_script: str) -> List[str]:
    """Extract RTL signals probed in the testbench."""
    signals = set()

    # 1. C++ harness: top->signal_name or top.signal_name
    for m in re.finditer(r'(?:top->|top\.)(\w+)', tb_script):
        sig = m.group(1)
        if sig not in NON_SIGNAL_PROBES and not sig.startswith('_') and len(sig) >= MIN_SIGNAL_NAME_LEN:
            signals.add(sig)

    # 2. SystemVerilog testbench: hierarchical probe
    #    dut.signal_name, ibex_i.id_stage_i.signal_name, etc.
    for m in re.finditer(r'(?:dut\.|ibex_i\.|u_ibex_core\.)([\w.]+)', tb_script):
        path = m.group(1)
        # Get the last signal name in the hierarchy
        parts = path.split('.')
        for part in parts:
            if part not in NON_SIGNAL_PROBES and not part.startswith('_') and len(part) >= MIN_SIGNAL_NAME_LEN:
                signals.add(part)

    # 3. SystemVerilog $display CHECK statements
    #    $display("CHECK_%s signal=%d", ..., top->signal);
    for m in re.finditer(r'\$display\s*\(\s*"[^"]*(\w+)=%[dbh]', tb_script):
        sig = m.group(1)
        if sig not in NON_SIGNAL_PROBES and not sig.startswith('_') and len(sig) >= MIN_SIGNAL_NAME_LEN:
            signals.add(sig)

    # 4. SystemVerilog direct signal checks in TB
    #    if (dut.signal_name !== expected)
    for m in re.finditer(r'(?:dut\.|u_ibex_core\.|ibex_i\.)(\w+)', tb_script):
        sig = m.group(1)
        if sig not in NON_SIGNAL_PROBES and not sig.startswith('_') and len(sig) >= MIN_SIGNAL_NAME_LEN:
            signals.add(sig)

    # 5. Build signal alias map from SV assign statements
    #    assign tb_signal = rtl_signal;
    aliases = {}
    for m in re.finditer(r'assign\s+(\w+)\s*=\s*(\w+)\s*;', tb_script):
        tb_sig, rtl_sig = m.group(1), m.group(2)
        if rtl_sig not in NON_SIGNAL_PROBES and len(rtl_sig) >= MIN_SIGNAL_NAME_LEN:
            aliases[tb_sig] = rtl_sig
            # Also add the RTL signal name
            signals.add(rtl_sig)

    # 6. For hierarchical probes, add all intermediate signals
    #    dut.cs_registers_i.priv_lvl_q -> add priv_lvl_q
    for m in re.finditer(r'(?:dut\.|ibex_i\.)([\w.]+)', tb_script):
        path = m.group(1)
        parts = path.split('.')
        for part in parts:
            if part not in NON_SIGNAL_PROBES and not part.startswith('_') and len(part) >= MIN_SIGNAL_NAME_LEN:
                signals.add(part)

    return sorted(signals)


def is_full_chip_dut(dut_modules: List[str], tb_script: str = '') -> bool:
    """Check if the test uses full-chip DUT."""
    for mod in dut_modules:
        if mod in FULL_CHIP_DUTS:
            return True
        mod_lower = mod.lower()
        if any(kw in mod_lower for kw in ['_core', '_top', 'chip_', '_chip', 'simple_system']):
            return True

    # fusesoc-based full-chip tests (e.g., ibex_simple_system)
    if re.search(r'fusesoc.*run.*--target=sim', tb_script):
        if re.search(r'(ibex_simple_system|Vibex_simple_system|lowrisc:ibex:ibex_simple_system)', tb_script):
            return True
        # fusesoc + --meminit=ram,... (SW test running on full core)
        if re.search(r'--meminit=ram', tb_script):
            return True

    # Heuristic: if the TB instantiates ibex_core directly (even if top module is 'tb')
    if re.search(r'\bibex_core\b\s+(?:#\(|\w+\s*\()', tb_script):
        # Check if this is a minimal wrapper (few signals connected) or full integration
        # Full integration typically connects 30+ ports
        n_ports = len(re.findall(r'\.\w+\s*\(', tb_script))
        if n_ports > 30:
            return True

    return False


def has_hierarchical_probe(tb_script: str) -> bool:
    """Check if testbench uses hierarchical signal probing (dut.sub.signal or ibex_i.sub.signal)."""
    # Look for multi-level hierarchy in signal references
    # e.g., dut.cs_registers_i.priv_lvl_q, ibex_i.id_stage_i.regfile_we
    for m in re.finditer(r'(?:dut\.|ibex_i\.|u_ibex_core\.)(\w+\.\w+)', tb_script):
        return True
    return False


def module_to_filename(module_name: str) -> str:
    """Map Verilog module name to canonical filename.
    e.g., 'ibex_prefetch_buffer' -> 'ibex_prefetch_buffer.sv'
          'ibex_cs_registers' -> 'ibex_cs_registers.sv'
    """
    return f'{module_name}.sv'


def extract_basename(filepath: str) -> str:
    return os.path.basename(filepath)


def extract_features(pr_record: dict) -> PRFeatures:
    """Extract all observable features from a PR record."""
    pr_number = pr_record.get('number', 0)
    pr_title = pr_record.get('title', '')
    org = pr_record.get('org', '')
    repo = pr_record.get('repo', '')

    feat = PRFeatures(
        pr_number=pr_number,
        pr_title=pr_title,
        org=org,
        repo=repo,
    )

    # --- From PR_meta ---
    modified_files = pr_record.get('modified_files', [])
    feat.total_modified_files = len(modified_files)
    feat.fix_rtl_files = [f for f in modified_files if is_rtl_file(f)]
    feat.fix_rtl_file_count = len(feat.fix_rtl_files)

    # --- From test (tb_script) ---
    tb_script = pr_record.get('tb_script', '') or ''
    feat.test_dut_modules = extract_top_modules(tb_script)
    feat.test_probe_signals = extract_probe_signals(tb_script)
    feat.test_is_full_chip = is_full_chip_dut(feat.test_dut_modules, tb_script)
    feat.test_has_hierarchical_probe = has_hierarchical_probe(tb_script)

    # --- From fix_patch ---
    fix_patch = pr_record.get('fix_patch', '') or ''
    feat.all_hunks = parse_hunks(fix_patch)
    feat.rtl_hunks = [h for h in feat.all_hunks if is_rtl_file(h.file)]

    # --- Cross features ---
    # probe_in_fix: do any probe signals appear in fix_patch?
    for signal in feat.test_probe_signals:
        for hunk in feat.rtl_hunks:
            if signal in hunk.text:
                feat.probe_in_fix = True
                if signal not in feat.probe_in_fix_signals:
                    feat.probe_in_fix_signals.append(signal)
                break

    # probe_assigned_in_fix: does any probe signal have an ASSIGNMENT in fix_patch?
    # This is a stronger signal than probe_in_fix — the signal is not just mentioned
    # in the hunk text, but is actually being assigned (defined) there.
    for signal in feat.probe_in_fix_signals:
        assignments = find_signal_assignments(signal, feat.rtl_hunks)
        if assignments:
            feat.probe_assigned_in_fix = True
            if signal not in feat.probe_assigned_in_fix_signals:
                feat.probe_assigned_in_fix_signals.append(signal)

    # dut_matches_fix: does DUT module map to a fix file?
    for dut in feat.test_dut_modules:
        expected_file = module_to_filename(dut)
        for f in feat.fix_rtl_files:
            if expected_file in extract_basename(f) or extract_basename(f).startswith(dut):
                feat.dut_matches_fix = True
                if f not in feat.dut_matched_files:
                    feat.dut_matched_files.append(f)

    # fix_files_matching_dut
    for f in feat.fix_rtl_files:
        basename = extract_basename(f)
        for dut in feat.test_dut_modules:
            if module_to_filename(dut) in basename or basename.startswith(dut):
                if f not in feat.fix_files_matching_dut:
                    feat.fix_files_matching_dut.append(f)

    return feat


# ============================================================
# Step 1: Orchestrator — Route
# ============================================================

def route(feat: PRFeatures) -> PRFeatures:
    """Route PR to the appropriate annotation method."""

    f = feat
    n_files = f.fix_rtl_file_count
    n_duts = len(f.test_dut_modules)

    # ==========================================
    # 前置排除：明显不适合的情况
    # ==========================================

    # 排除 1: 大量文件系统性变更
    if n_files >= 8:
        feat.route_method = 'EXCLUDE'
        feat.route_reason = f'Systemic refactor ({n_files} RTL files) — not suitable for single-file root cause localization'
        feat.route_confidence = 'EXCLUDE'
        return feat

    # 排除 2: 没有 fix_patch 中的 RTL hunk
    if len(f.rtl_hunks) == 0:
        feat.route_method = 'EXCLUDE'
        feat.route_reason = 'No RTL hunks in fix_patch'
        feat.route_confidence = 'EXCLUDE'
        return feat

    # ==========================================
    # 路由决策树
    # ==========================================

    # ─── 分支 1: 单文件 fix ───
    if n_files == 1:
        target_file = f.fix_rtl_files[0]

        # 1a: probe 信号被赋值在 fix 中 + DUT 明确
        if f.probe_assigned_in_fix and (not f.test_is_full_chip or f.dut_matches_fix or f.test_has_hierarchical_probe):
            feat.route_method = 'Method A'
            feat.route_reason = 'Single file fix + probe signal ASSIGNED in fix_patch + clear DUT mapping'
            feat.route_params = {
                'target_file': target_file,
                'dut_modules': f.test_dut_modules,
                'assigned_signals': f.probe_assigned_in_fix_signals,
                'rtl_hunks': [h for h in f.rtl_hunks if h.file == target_file],
            }
            feat.route_confidence = 'HIGH'

        # 1b: probe 在 fix 中但未被赋值（症状型 test）
        elif f.probe_in_fix and not f.probe_assigned_in_fix:
            feat.route_method = 'Method B'
            feat.route_reason = 'Single file fix, probe signal in fix_patch but NOT assigned (symptom-type test)'
            feat.route_params = {
                'target_file': target_file,
                'candidate_hunks': [h for h in f.rtl_hunks if h.file == target_file],
                'search_strategy': 'single_file_exhaustive',
            }
            feat.route_confidence = 'MEDIUM'

        # 1c: probe 不在 fix 中
        elif not f.probe_in_fix:
            feat.route_method = 'Method B'
            feat.route_reason = 'Single file fix but probe signal not in fix_patch (symptom-type test)'
            feat.route_params = {
                'target_file': target_file,
                'candidate_hunks': [h for h in f.rtl_hunks if h.file == target_file],
                'search_strategy': 'single_file_exhaustive',
            }
            feat.route_confidence = 'MEDIUM'

        # 1d: probe 被赋值了但 DUT 不匹配（罕见）
        else:
            feat.route_method = 'Method B'
            feat.route_reason = 'Single file fix, probe assigned but no DUT match'
            feat.route_params = {
                'target_file': target_file,
                'candidate_hunks': [h for h in f.rtl_hunks if h.file == target_file],
            }
            feat.route_confidence = 'MEDIUM'

    # ─── 分支 2: 少文件 fix (2-3 files) ───
    elif n_files <= 3:
        matching = f.fix_files_matching_dut

        # 2a: DUT 精准匹配其中一个 fix 文件 + probe 被赋值
        if len(matching) == 1 and f.probe_assigned_in_fix:
            feat.route_method = 'Method A+B'
            feat.route_reason = f'Multi-file fix, DUT matches {extract_basename(matching[0])}, probe ASSIGNED in fix'
            feat.route_params = {
                'primary_file': matching[0],
                'other_files': [f for f in f.fix_rtl_files if f != matching[0]],
                'dut_modules': f.test_dut_modules,
                'assigned_signals': f.probe_assigned_in_fix_signals,
                'primary_hunks': [h for h in f.rtl_hunks if h.file == matching[0]],
                'other_hunks': [h for h in f.rtl_hunks if h.file != matching[0]],
            }
            feat.route_confidence = 'HIGH'

        # 2b: DUT 匹配 + probe 在 fix 但未赋值
        elif len(matching) >= 1 and not f.probe_assigned_in_fix:
            feat.route_method = 'Method B'
            feat.route_reason = f'Multi-file fix, DUT matches but probe signal not assigned in fix'
            feat.route_params = {
                'candidate_hunks': f.rtl_hunks,
                'search_strategy': 'same_file_priority',
                'preferred_files': matching,
            }
            feat.route_confidence = 'MEDIUM'

        # 2c: DUT 不明确匹配
        else:
            if f.test_is_full_chip:
                feat.route_method = 'Method B-optimized'
                feat.route_reason = f'Multi-file fix, no clear DUT match, full-chip test'
                feat.route_params = {
                    'candidate_hunks': f.rtl_hunks,
                    'search_strategy': 'llm_prioritized',
                }
                feat.route_confidence = 'LOW'
            else:
                feat.route_method = 'Method B'
                feat.route_reason = f'Multi-file fix, no clear DUT match'
                feat.route_params = {
                    'candidate_hunks': f.rtl_hunks,
                    'search_strategy': 'same_file_priority',
                }
                feat.route_confidence = 'MEDIUM'

    # ─── 分支 3: 较多文件 fix (4-7 files) ───
    else:  # 4 <= n_files <= 7 (since >=8 excluded above)
        matching = f.fix_files_matching_dut

        # 3a: DUT 精准匹配 + probe 被赋值 + 非全芯片
        if len(matching) == 1 and f.probe_assigned_in_fix and not f.test_is_full_chip:
            feat.route_method = 'Method A+B'
            feat.route_reason = f'Multi-file ({n_files}) fix, DUT matches one file, non-full-chip test'
            feat.route_params = {
                'primary_file': matching[0],
                'other_files': [x for x in f.fix_rtl_files if x != matching[0]],
                'dut_modules': f.test_dut_modules,
                'assigned_signals': f.probe_assigned_in_fix_signals,
            }
            feat.route_confidence = 'MEDIUM'

        # 3b: 其余 — 全芯片 SW 或 DUT 不明确
        elif f.test_is_full_chip and f.test_has_hierarchical_probe:
            feat.route_method = 'Method B-optimized'
            feat.route_reason = f'Multi-file ({n_files}) + full-chip with hierarchical probe'
            feat.route_params = {
                'candidate_hunks': f.rtl_hunks,
                'search_strategy': 'llm_prioritized',
                'hierarchical_probe': True,
            }
            feat.route_confidence = 'LOW'

        elif f.test_is_full_chip:
            feat.route_method = 'Method B-optimized'
            feat.route_reason = f'Multi-file ({n_files}) + full-chip SW test, need LLM prioritization'
            feat.route_params = {
                'candidate_hunks': f.rtl_hunks,
                'search_strategy': 'llm_prioritized',
            }
            feat.route_confidence = 'LOW'

        else:
            feat.route_method = 'Method B'
            feat.route_reason = f'Multi-file ({n_files}) fix, exhaustive bisection'
            feat.route_params = {
                'candidate_hunks': f.rtl_hunks,
                'search_strategy': 'same_file_priority',
            }
            feat.route_confidence = 'MEDIUM'

    return feat


# ============================================================
# Method A: Signal Tracing — Root Cause Hunk Identification
# ============================================================

# Common Verilog keywords that appear in expressions — filtered during signal extraction
VERILOG_KEYWORDS_IN_EXPR = {
    'assign', 'always', 'always_comb', 'always_ff', 'always_latch',
    'posedge', 'negedge', 'begin', 'end', 'if', 'else', 'case', 'endcase',
    'input', 'output', 'inout', 'wire', 'reg', 'logic',
    'module', 'endmodule', 'signed', 'unsigned',
    'unique', 'priority', 'default', 'generate', 'endgenerate',
    'genvar', 'parameter', 'localparam', 'for', 'foreach',
    'automatic', 'static', 'import', 'package', 'typedef', 'enum', 'struct',
    'function', 'endfunction', 'task', 'endtask',
    'initial', 'final', 'fork', 'join', 'join_any', 'join_none',
    'assert', 'assume', 'cover', 'property',
    'posedge', 'negedge', 'or', 'and',
    'return', 'continue', 'break',
    'specify', 'endspecify',
    'bind', 'endbind',
}


@dataclass
class TraceStep:
    """One step in a signal trace chain."""
    signal: str
    hunk_id: str
    file: str
    line_prefix: str        # '+', '-', or ' '
    line_text: str          # full assignment line (without prefix)
    rhs: str                # right-hand side expression
    rhs_signals: List[str]  # signal names extracted from RHS
    action: str             # 'FOUND_ROOT', 'CONTINUE_FORWARD', 'STOP_REGISTER', 'STOP_INPUT', 'STOP_COMPLEX', 'STOP_DEPTH'


@dataclass
class MethodAResult:
    """Result of running Method A on one PR."""
    pr_number: int
    status: str = ''        # 'SUCCESS', 'PARTIAL_TRACE', 'NO_PROBE_IN_FIX', 'NO_ASSIGNMENT', 'NO_RTL_HUNKS'
    trace_chains: List[List[TraceStep]] = field(default_factory=list)
    root_cause_hunk_ids: List[str] = field(default_factory=list)
    num_hunks_found: int = 0
    num_hunks_total: int = 0
    max_trace_depth: int = 0
    stop_reason: str = ''
    a2_used: bool = False   # whether A2 fallback was invoked


MAX_TRACE_DEPTH = 10


def _hunk_id(hunk: Hunk) -> str:
    """Create a stable identifier for a hunk: file_basename::header."""
    basename = os.path.basename(hunk.file)
    return f"{basename}::{hunk.header.strip()}"


def _strip_line_prefix(line: str) -> Tuple[str, str]:
    """Strip diff prefix from a line. Returns (prefix, stripped_text).
    prefix is '+', '-', or ' ' (context).
    """
    if line.startswith('+') and not line.startswith('+++'):
        return '+', line[1:]
    elif line.startswith('-') and not line.startswith('---'):
        return '-', line[1:]
    elif line.startswith(' '):
        return ' ', line[1:]
    else:
        return '', line


def _is_likely_signal_name(token: str) -> bool:
    """Check if a token looks like a signal name (not a keyword, not a number)."""
    if not re.match(r'^[a-zA-Z_]\w*$', token):
        return False
    if token.lower() in VERILOG_KEYWORDS_IN_EXPR:
        return False
    # Filter pure numeric tokens
    if re.match(r'^\d+$', token):
        return False
    return True


def extract_rhs_signals(rhs: str) -> List[str]:
    """Extract signal names from a Verilog RHS expression.

    Handles operators, numbers, string literals, bit-selects, part-selects.
    Example: "req_i & fifo_ready & ~&rdata_outstanding_q"
         -> ['req_i', 'fifo_ready', 'rdata_outstanding_q']
    Example: "32'h0"
         -> []
    """
    # Remove string literals
    rhs_clean = re.sub(r'"[^"]*"', '', rhs)
    # Remove inline comments
    rhs_clean = re.sub(r'//.*$', '', rhs_clean)
    # Remove sized literals: 3'b000, 32'hdead_beef, 8'bx, 1'b1
    rhs_clean = re.sub(r"\d+\s*'\s*[bdhoBDHO]\s*[\w_]*", '', rhs_clean)
    # Remove plain decimal numbers (but not identifiers starting with digits — those aren't valid Verilog ids)
    rhs_clean = re.sub(r'\b\d+(?!\')\b', '', rhs_clean)

    # Extract all word tokens
    tokens = re.findall(r'[a-zA-Z_]\w*', rhs_clean)

    # Filter
    signals = []
    for t in tokens:
        if _is_likely_signal_name(t):
            signals.append(t)

    return signals


def _is_register_signal(sig: str) -> bool:
    """Heuristic: register signals typically end with _q or _r or _d (next-state)."""
    return sig.endswith('_q') or sig.endswith('_r') or sig.endswith('_d')


def _is_input_signal(sig: str) -> bool:
    """Heuristic: input ports typically end with _i."""
    return sig.endswith('_i')


def _is_simple_forward(rhs: str, signals: List[str]) -> bool:
    """Check if RHS is a simple signal forward: just one signal, possibly negated/inverted.

    Examples:
      valid_req           -> True
      ~valid_req          -> True
      !valid_req          -> True
      req_i & fifo_ready  -> False (multiple signals)
      1'b1                -> False (no signals)
    """
    if len(signals) != 1:
        return False
    # Allow optional unary operator prefix
    rhs_stripped = rhs.strip()
    # Remove leading ~, !, -, +
    rhs_stripped = re.sub(r'^[~!\-+]\s*', '', rhs_stripped)
    # Remove bit/part select: signal[3:0] or signal[0]
    rhs_stripped = re.sub(r'\[[^\]]*\]', '', rhs_stripped)
    rhs_stripped = rhs_stripped.strip()
    return rhs_stripped == signals[0]


def _classify_rhs(rhs: str, rhs_signals: List[str]) -> Tuple[str, List[str]]:
    """Classify RHS to decide whether to continue tracing.

    Returns: (classification, signals_to_continue_tracing)

    Classifications:
      CONSTANT:          no signals in RHS -> STOP
      SIMPLE_FORWARD:    one signal, no complex operators -> CONTINUE tracing that signal
      ALL_REGISTER:      all signals are registers (_q/_r/_d) -> STOP (at register boundary)
      ALL_INPUT:         all signals are inputs (_i) -> STOP (at input boundary)
      COMPLEX_COMB:      multiple signals, some combinational -> CONTINUE tracing comb signals
      COMPLEX_SAFE:      complex but all operands are registers/inputs -> STOP
    """
    if len(rhs_signals) == 0:
        return 'CONSTANT', []

    if _is_simple_forward(rhs, rhs_signals):
        return 'SIMPLE_FORWARD', rhs_signals

    # Separate register, input, and combinational signals
    reg_sigs = [s for s in rhs_signals if _is_register_signal(s)]
    input_sigs = [s for s in rhs_signals if _is_input_signal(s)]
    comb_sigs = [s for s in rhs_signals if not _is_register_signal(s) and not _is_input_signal(s)]

    if len(comb_sigs) == 0:
        if len(reg_sigs) > 0:
            return 'ALL_REGISTER', []
        else:
            return 'ALL_INPUT', []

    if len(reg_sigs) + len(input_sigs) == len(rhs_signals):
        return 'COMPLEX_SAFE', comb_sigs

    return 'COMPLEX_COMB', comb_sigs


def _try_join_multiline(lines: List[str], start_idx: int, prefix: str) -> str:
    """Join consecutive lines with the same diff prefix into a single logical line.

    Stops when a line ending with ';' is found, or when the prefix changes.
    Returns the joined text (with all prefixes stripped and spaces between lines).
    """
    _, first = _strip_line_prefix(lines[start_idx])
    parts = [first]
    j = start_idx + 1
    while j < len(lines):
        np, ns = _strip_line_prefix(lines[j])
        if np != prefix:
            break
        # Skip comment-only continuation (unlikely but safe)
        if ns.strip().startswith('//') or ns.strip().startswith('/*'):
            break
        parts.append(ns)
        if ns.rstrip().endswith(';'):
            # Found the terminator — return joined text
            return ' '.join(parts)
        j += 1
    # No terminator found — return None to indicate failure
    return None


def find_signal_assignments(signal: str, hunks: List[Hunk]) -> List[Tuple[Hunk, str, str, str]]:
    """Find all assignments to `signal` in the given hunks.

    Returns list of (hunk, line_prefix, stripped_line, matched_rhs).
    Searches for:
      assign signal = rhs;              (single-line continuous assignment)
      assign signal = part1 &           (multi-line continuous assignment)
                      part2;
      signal = rhs;                     (blocking, in always_comb)
      signal <= rhs;                    (non-blocking, in always_ff)
    """
    results = []
    escaped = re.escape(signal)

    # Single-line patterns (require ; on the same line)
    pattern_assign_1l = re.compile(rf'^\s*assign\s+{escaped}\s*(?:\[[^\]]*\])?\s*=\s*(.+);\s*$')
    pattern_blocking_1l = re.compile(rf'^\s*{escaped}\s*=\s*(.+);\s*$')
    pattern_nonblock_1l = re.compile(rf'^\s*{escaped}\s*<=\s*(.+);\s*$')

    # Multi-line start patterns (no ; on this line, but looks like an assignment start)
    pattern_assign_start = re.compile(rf'^\s*assign\s+{escaped}\s*(?:\[[^\]]*\])?\s*=\s*(.+)')
    pattern_blocking_start = re.compile(rf'^\s*{escaped}\s*=\s*(.+)')
    pattern_nonblock_start = re.compile(rf'^\s*{escaped}\s*<=\s*(.+)')

    # Full patterns for joined multi-line text
    pattern_assign_full = re.compile(rf'^\s*assign\s+{escaped}\s*(?:\[[^\]]*\])?\s*=\s*(.+);\s*$')
    pattern_blocking_full = re.compile(rf'^\s*{escaped}\s*=\s*(.+);\s*$')
    pattern_nonblock_full = re.compile(rf'^\s*{escaped}\s*<=\s*(.+);\s*$')

    for hunk in hunks:
        lines = hunk.lines
        i = 0
        while i < len(lines):
            line = lines[i]
            prefix, stripped = _strip_line_prefix(line)
            if prefix == '':
                i += 1
                continue

            # Skip pure comment lines
            if stripped.strip().startswith('//') or stripped.strip().startswith('/*'):
                i += 1
                continue

            matched = False

            # --- Try single-line patterns first ---
            m = pattern_assign_1l.match(stripped)
            if m:
                results.append((hunk, prefix, stripped, m.group(1)))
                matched = True
            else:
                m = pattern_blocking_1l.match(stripped)
                if m:
                    results.append((hunk, prefix, stripped, m.group(1)))
                    matched = True
                else:
                    m = pattern_nonblock_1l.match(stripped)
                    if m:
                        results.append((hunk, prefix, stripped, m.group(1)))
                        matched = True

            # --- If no single-line match, try multi-line ---
            if not matched:
                # Check for multi-line assign start (has signal = expr but no ;)
                m_start = pattern_assign_start.match(stripped)
                if m_start and not stripped.rstrip().endswith(';'):
                    joined = _try_join_multiline(lines, i, prefix)
                    if joined:
                        m_full = pattern_assign_full.match(joined)
                        if m_full:
                            results.append((hunk, prefix, joined, m_full.group(1)))

                # Check for multi-line blocking assignment start
                if not matched:
                    m_start = pattern_blocking_start.match(stripped)
                    if m_start and not stripped.rstrip().endswith(';'):
                        joined = _try_join_multiline(lines, i, prefix)
                        if joined:
                            m_full = pattern_blocking_full.match(joined)
                            if m_full:
                                results.append((hunk, prefix, joined, m_full.group(1)))

                # Check for multi-line nonblocking assignment start
                if not matched:
                    m_start = pattern_nonblock_start.match(stripped)
                    if m_start and not stripped.rstrip().endswith(';'):
                        joined = _try_join_multiline(lines, i, prefix)
                        if joined:
                            m_full = pattern_nonblock_full.match(joined)
                            if m_full:
                                results.append((hunk, prefix, joined, m_full.group(1)))

            i += 1

    return results


def run_method_a(feat: PRFeatures) -> MethodAResult:
    """Run Method A signal tracing on a single PR.

    Algorithm:
      1. For each probe signal found in fix_patch, find its assignments
      2. For each assignment, extract RHS signals
      3. If RHS is a simple forward, continue tracing the forwarded signal
      4. Stop at register boundaries (_q/_r/_d), inputs (_i), or complex expressions
      5. Collect all hunks visited during tracing as root_cause_hunks
    """
    result = MethodAResult(
        pr_number=feat.pr_number,
        num_hunks_total=len(feat.rtl_hunks),
    )

    if len(feat.rtl_hunks) == 0:
        result.status = 'NO_RTL_HUNKS'
        result.stop_reason = 'No RTL hunks in fix_patch'
        return result

    # Get probe signals that appear in fix_patch
    signals_in_fix = list(feat.probe_in_fix_signals)
    if not signals_in_fix:
        result.status = 'NO_PROBE_IN_FIX'
        result.stop_reason = 'No probe signals found in fix_patch'
        return result

    # BFS-style signal tracing
    visited_signals = set()
    signal_queue = list(signals_in_fix)
    all_root_hunk_ids = set()
    all_trace_chains = []
    global_depth = 0

    for start_signal in signals_in_fix:
        chain = []
        current_signals = [start_signal]
        depth = 0

        while current_signals and depth < MAX_TRACE_DEPTH:
            next_signals = []

            for sig in current_signals:
                if sig in visited_signals:
                    continue
                visited_signals.add(sig)

                # Find assignments to this signal in RTL hunks
                assignments = find_signal_assignments(sig, feat.rtl_hunks)

                if not assignments:
                    # Signal not assigned in fix_patch — could be a usage, not definition
                    # Don't fail; just record that no assignment was found for this signal
                    step = TraceStep(
                        signal=sig,
                        hunk_id='',
                        file='',
                        line_prefix='',
                        line_text=f'(no assignment found for {sig})',
                        rhs='',
                        rhs_signals=[],
                        action='FOUND_ROOT',  # The hunk referencing this signal is still relevant
                    )
                    chain.append(step)
                    continue

                for hunk, prefix, stripped_line, rhs in assignments:
                    hid = _hunk_id(hunk)
                    all_root_hunk_ids.add(hid)

                    # Extract RHS signals
                    rhs_sigs = extract_rhs_signals(rhs)

                    # Classify RHS
                    classification, continue_sigs = _classify_rhs(rhs, rhs_sigs)

                    # Determine action
                    if classification == 'CONSTANT':
                        action = 'FOUND_ROOT'
                    elif classification == 'SIMPLE_FORWARD':
                        action = 'CONTINUE_FORWARD'
                    elif classification in ('ALL_REGISTER', 'ALL_INPUT', 'COMPLEX_SAFE'):
                        action = 'STOP_REGISTER' if classification == 'ALL_REGISTER' else \
                                 'STOP_INPUT' if classification == 'ALL_INPUT' else \
                                 'STOP_REGISTER'
                    elif classification == 'COMPLEX_COMB':
                        action = 'STOP_COMPLEX'
                    else:
                        action = 'FOUND_ROOT'

                    step = TraceStep(
                        signal=sig,
                        hunk_id=hid,
                        file=hunk.file,
                        line_prefix=prefix,
                        line_text=stripped_line,
                        rhs=rhs,
                        rhs_signals=rhs_sigs,
                        action=action,
                    )
                    chain.append(step)

                    # Continue tracing if appropriate
                    if action in ('CONTINUE_FORWARD', 'STOP_COMPLEX'):
                        next_signals.extend(continue_sigs)

            if next_signals:
                depth += 1
                global_depth = max(global_depth, depth)
            current_signals = next_signals

        if chain:
            all_trace_chains.append(chain)

    result.trace_chains = all_trace_chains
    result.root_cause_hunk_ids = sorted(all_root_hunk_ids)
    result.num_hunks_found = len(all_root_hunk_ids)
    result.max_trace_depth = global_depth

    if all_root_hunk_ids:
        result.status = 'SUCCESS'
        result.stop_reason = f'Traced {len(all_root_hunk_ids)} hunks, max depth {global_depth}'
    elif all_trace_chains:
        result.status = 'PARTIAL_TRACE'
        result.stop_reason = 'Found trace chains but no definitive root cause hunks'
    else:
        result.status = 'NO_ASSIGNMENT'
        result.stop_reason = 'Probe signals in fix but no assignments found'

    # --- A2 Fallback: if PARTIAL_TRACE, try context-driven signal discovery ---
    if result.status == 'PARTIAL_TRACE':
        a2_result = run_method_a2(feat, result)
        if a2_result.status == 'SUCCESS':
            return a2_result

    return result


def run_method_a_on_all(results: List[PRFeatures]) -> List[MethodAResult]:
    """Run Method A on all routed PR results."""
    method_a_results = []
    for feat in results:
        ma = run_method_a(feat)
        method_a_results.append(ma)
    return method_a_results


# ============================================================
# Plan 1 (A2): Context-Driven Signal Discovery
# ============================================================
# For PARTIAL_TRACE cases: extract ALL signals assigned in hunks
# where probe signals appear. These are root cause candidates.

def _find_all_assignments_in_hunk(hunk: Hunk) -> List[Tuple[str, str, str]]:
    """Find all signals assigned in a hunk (in + or - lines, not context).

    Returns list of (signal_name, line_prefix, stripped_line).
    """
    results = []
    for line in hunk.lines:
        prefix, stripped = _strip_line_prefix(line)
        if prefix not in ('+', '-'):
            continue
        if stripped.strip().startswith('//') or stripped.strip().startswith('/*'):
            continue

        # assign signal = ...
        m = re.match(r'^\s*assign\s+(\w+)\s*(?:\[[^\]]*\])?\s*=\s*(.+?);?\s*$', stripped)
        if m:
            results.append((m.group(1), prefix, stripped))
            continue

        # signal <= ... (nonblocking, in always_ff)
        m = re.match(r'^\s*(\w+)\s*<=\s*(.+?);?\s*$', stripped)
        if m:
            results.append((m.group(1), prefix, stripped))
            continue

        # signal = ... (blocking, in always_comb) — be conservative to avoid false matches
        m = re.match(r'^\s*(\w+)\s*=\s*(.+?);\s*$', stripped)
        if m:
            sig = m.group(1)
            # Filter noise: skip single-char, keywords, numbers
            if len(sig) >= 3 and sig.lower() not in VERILOG_KEYWORDS_IN_EXPR:
                results.append((sig, prefix, stripped))

    return results


def _find_hunks_containing_signals(signals: List[str], hunks: List[Hunk]) -> List[Hunk]:
    """Return hunks that contain any of the given signals in their text."""
    result = []
    seen = set()
    for hunk in hunks:
        hid = _hunk_id(hunk)
        if hid in seen:
            continue
        hunk_text = hunk.text
        for sig in signals:
            if sig in hunk_text:
                result.append(hunk)
                seen.add(hid)
                break
    return result


def run_method_a2(feat: PRFeatures, method_a_result: MethodAResult) -> MethodAResult:
    """Plan 1 (A2): Context-driven signal discovery for PARTIAL_TRACE cases.

    When Method A finds probe signals in hunks but no assignments to them,
    A2 asks: what signals ARE assigned in those same hunks?
    Those assigned signals are the root cause candidates.
    """
    # Only apply to PARTIAL_TRACE cases
    if method_a_result.status != 'PARTIAL_TRACE':
        return method_a_result

    if len(feat.rtl_hunks) == 0:
        return method_a_result

    # Find hunks containing probe signals
    relevant_hunks = _find_hunks_containing_signals(
        feat.probe_in_fix_signals, feat.rtl_hunks
    )

    if not relevant_hunks:
        return method_a_result

    # Extract all signals assigned in those hunks
    all_assigned = []
    seen_sigs = set()
    root_hunk_ids = set()

    for hunk in relevant_hunks:
        hid = _hunk_id(hunk)
        assignments = _find_all_assignments_in_hunk(hunk)
        if assignments:
            root_hunk_ids.add(hid)
        for sig, prefix, line in assignments:
            if sig not in seen_sigs:
                seen_sigs.add(sig)
                all_assigned.append((sig, hid, prefix, line))

    # Build trace chains from discovered signals
    new_chains = []
    for sig, hid, prefix, line in all_assigned:
        rhs = ''
        # Try to extract RHS
        m = re.search(r'=\s*(.+?);?\s*$', line)
        if m:
            rhs = m.group(1)
        rhs_sigs = extract_rhs_signals(rhs)
        step = TraceStep(
            signal=sig,
            hunk_id=hid,
            file='',  # will be filled from hunk
            line_prefix=prefix,
            line_text=line,
            rhs=rhs,
            rhs_signals=rhs_sigs,
            action='FOUND_ROOT',
        )
        new_chains.append([step])

    if root_hunk_ids:
        # Merge with existing Method A results
        merged_hunk_ids = list(set(method_a_result.root_cause_hunk_ids) | root_hunk_ids)
        result = MethodAResult(
            pr_number=feat.pr_number,
            status='SUCCESS',
            trace_chains=method_a_result.trace_chains + new_chains,
            root_cause_hunk_ids=sorted(merged_hunk_ids),
            num_hunks_found=len(merged_hunk_ids),
            num_hunks_total=method_a_result.num_hunks_total,
            max_trace_depth=method_a_result.max_trace_depth,
            stop_reason=f'A2: discovered {len(all_assigned)} signals assigned in probe-containing hunks',
            a2_used=True,
        )
        return result

    return method_a_result


# ============================================================
# Plan 2: Reverse Dependency Tracing (fix_patch-based)
# ============================================================
# Build a signal→assignment map from the full fix_patch (context + changes),
# then trace backwards from probe signals to find modified dependencies.

def _build_fixpatch_signal_map(feat: PRFeatures) -> dict:
    """Build a signal→[assignments] map from ALL lines in the fix_patch.

    Searches context lines ( ), added lines (+), and removed lines (-).
    Returns: {signal_name: [(hunk_id, line_prefix, rhs, rhs_signals), ...]}
    """
    from collections import defaultdict
    sig_map = defaultdict(list)

    for hunk in feat.rtl_hunks:
        hid = _hunk_id(hunk)
        # Process each line — use same multi-line logic as find_signal_assignments
        lines = hunk.lines
        i = 0
        while i < len(lines):
            line = lines[i]
            prefix, stripped = _strip_line_prefix(line)
            if prefix == '':
                i += 1
                continue
            if stripped.strip().startswith('//') or stripped.strip().startswith('/*'):
                i += 1
                continue

            # Try to match any signal assignment in this line
            for pattern_type in ['assign', 'blocking', 'nonblocking']:
                if pattern_type == 'assign':
                    m = re.match(r'^\s*assign\s+(\w+)\s*(?:\[[^\]]*\])?\s*=\s*(.+?);?\s*$', stripped)
                elif pattern_type == 'nonblocking':
                    m = re.match(r'^\s*(\w+)\s*<=\s*(.+?);?\s*$', stripped)
                else:  # blocking
                    m = re.match(r'^\s*(\w+)\s*=\s*(.+?);\s*$', stripped)

                if m:
                    sig = m.group(1)
                    # Filter noise
                    if len(sig) < 2 or sig.lower() in VERILOG_KEYWORDS_IN_EXPR:
                        break
                    rhs = m.group(2)

                    # Check for multi-line continuation
                    if not stripped.rstrip().endswith(';'):
                        joined = _try_join_multiline(lines, i, prefix)
                        if joined:
                            # Re-extract RHS from joined text
                            if pattern_type == 'assign':
                                m2 = re.match(r'^\s*assign\s+\w+\s*(?:\[[^\]]*\])?\s*=\s*(.+);\s*$', joined)
                            elif pattern_type == 'nonblocking':
                                m2 = re.match(r'^\s*\w+\s*<=\s*(.+);\s*$', joined)
                            else:
                                m2 = re.match(r'^\s*\w+\s*=\s*(.+);\s*$', joined)
                            if m2:
                                rhs = m2.group(1)

                    rhs_sigs = extract_rhs_signals(rhs)
                    sig_map[sig].append((hid, prefix, rhs, rhs_sigs))
                    break  # matched one pattern, stop

            i += 1

    return dict(sig_map)


def _get_modified_signals(feat: PRFeatures) -> set:
    """Get the set of signals that are ASSIGNED in changed lines (+ or -)."""
    modified = set()
    for hunk in feat.rtl_hunks:
        for sig, prefix, _ in _find_all_assignments_in_hunk(hunk):
            modified.add(sig)
    return modified


def run_method_plan2(feat: PRFeatures, method_a_result: MethodAResult,
                     max_depth: int = 5) -> MethodAResult:
    """Plan 2: Reverse dependency tracing.

    Builds a dependency map from the full fix_patch (context + changes),
    then traces backwards from probe signals to find signals in the
    dependency chain that were modified by the fix_patch.

    This handles two cases:
    1. PARTIAL_TRACE: probe in fix context, trace to find modified RHS signals
    2. NO_PROBE_IN_FIX: try to find probe in context lines, then trace
    """
    if len(feat.rtl_hunks) == 0:
        return method_a_result

    # Build signal dependency map
    sig_map = _build_fixpatch_signal_map(feat)
    modified_signals = _get_modified_signals(feat)

    # Try all probe signals (not just those in fix)
    all_probes = feat.test_probe_signals if feat.test_probe_signals else feat.probe_in_fix_signals
    if not all_probes:
        return method_a_result

    traced_hunks = set(method_a_result.root_cause_hunk_ids)
    new_chains = list(method_a_result.trace_chains)
    found_any = False

    for probe in all_probes:
        if probe not in sig_map:
            continue

        chain = []
        visited = {probe}
        queue = [(probe, 0)]  # (signal, depth)

        while queue:
            sig, depth = queue.pop(0)
            if depth > max_depth:
                break

            if sig not in sig_map:
                continue

            for hid, prefix, rhs, rhs_sigs in sig_map[sig]:
                # Is this signal's RHS modified?
                rhs_modified = [s for s in rhs_sigs if s in modified_signals]
                action = 'FOUND_ROOT' if rhs_modified else 'CONTINUE_FORWARD'

                step = TraceStep(
                    signal=sig,
                    hunk_id=hid,
                    file='',
                    line_prefix=prefix,
                    line_text=f'{sig} = {rhs}',
                    rhs=rhs,
                    rhs_signals=rhs_sigs,
                    action=action,
                )
                chain.append(step)

                if rhs_modified:
                    traced_hunks.add(hid)
                    found_any = True

                # Continue tracing RHS signals
                for rs in rhs_sigs:
                    if rs not in visited and rs in sig_map:
                        visited.add(rs)
                        queue.append((rs, depth + 1))

        if chain:
            new_chains.append(chain)

    if found_any and traced_hunks:
        return MethodAResult(
            pr_number=feat.pr_number,
            status='SUCCESS',
            trace_chains=new_chains,
            root_cause_hunk_ids=sorted(traced_hunks),
            num_hunks_found=len(traced_hunks),
            num_hunks_total=method_a_result.num_hunks_total,
            max_trace_depth=max_depth,
            stop_reason=f'Plan2: traced {len(visited)} signals, found modified deps',
        )

    # If original was PARTIAL_TRACE, try Plan 1 fallback
    if method_a_result.status == 'PARTIAL_TRACE':
        a2_result = run_method_a2(feat, method_a_result)
        if a2_result.status == 'SUCCESS':
            return a2_result

    return method_a_result


def run_all_methods_on_all(
    results: List[PRFeatures]
) -> Tuple[List[MethodAResult], List[MethodAResult], List[MethodAResult]]:
    """Run Method A, A2, and Plan 2 on all PR results.

    Returns: (method_a, method_a2, method_plan2)
    """
    ma_results = []
    a2_results = []
    p2_results = []

    for feat in results:
        # Base Method A
        ma = run_method_a(feat)
        ma_results.append(ma)

        # Plan 1 (A2): context-driven discovery
        a2 = run_method_a2(feat, ma)
        a2_results.append(a2)

        # Plan 2: reverse dependency tracing
        p2 = run_method_plan2(feat, ma)
        p2_results.append(p2)

    return ma_results, a2_results, p2_results


# ============================================================
# Method B: Hunk Bisection with Simulation-Based Verification
# ============================================================
# When Method A fails (probe signal not assigned in fix_patch),
# Method B uses binary exclusion of hunks to find the minimal
# set needed for the test to pass.
#
# Prerequisites:
#   - Docker images for each PR: hwebench/lowrisc_m_ibex:pr-{number}
#   - Pull with: ./scripts/pull_images.sh ibex
#
# Algorithm:
#   1. Verify baseline: no patch → FAIL, full patch → PASS
#   2. Binary exclusion: split hunks into groups, test removing each group
#   3. Hunks whose removal causes FAIL → essential (root cause)
#   4. Hunks whose removal still PASS → unnecessary


@dataclass
class MethodBResult:
    """Result of running Method B bisection on one PR."""
    pr_number: int
    status: str = ''            # 'SUCCESS', 'SKIP_DOCKER_UNAVAILABLE', 'SKIP_ALREADY_COVERED'
    essential_hunk_ids: List[str] = field(default_factory=list)
    nonessential_hunk_ids: List[str] = field(default_factory=list)
    num_iterations: int = 0
    num_hunks_total: int = 0
    estimated_cost: str = ''    # e.g. '3-5 iterations, ~15 min'
    error: str = ''


class LocalSimulator:
    """Runs tb_script.sh using local Verilator + ibex source in WSL.

    Manages git checkout, applies partial patches, runs simulation.
    """

    IBEX_PATH = '/mnt/d/workspace/Verilog_debug/ibex-master'
    DATASET_PATH = '/mnt/d/workspace/Verilog_debug/hwe-bench-main/hwe-bench-main/datasets/lowRISC__ibex.jsonl'
    SIM_TIMEOUT = 300  # seconds per test

    def __init__(self, pr_number: int):
        self.pr_number = pr_number
        self._tb_script = None
        self._fix_patch = None
        self._base_sha = None
        self._loaded = False
        self._wsl = 'wsl --'

    def _wsl_run(self, cmd: str, timeout: int = None) -> Tuple[int, str, str]:
        """Run a command in WSL. Returns (returncode, stdout, stderr)."""
        import subprocess, os
        # Write command to workspace script file (accessible from WSL at same path)
        script = 'D:/workspace/Verilog_debug/_wsl_run.sh'
        with open(script, 'w', encoding='utf-8', newline='\n') as f:
            f.write('#!/bin/bash\nset -euo pipefail\n' + cmd + '\n')
        wsl_script = '/mnt/d/workspace/Verilog_debug/_wsl_run.sh'
        full_cmd = f'{self._wsl} bash {wsl_script}'
        t = timeout or self.SIM_TIMEOUT
        try:
            result = subprocess.run(full_cmd, shell=True, capture_output=True,
                                    text=True, timeout=t, errors='replace')
            return result.returncode, result.stdout, result.stderr
        except subprocess.TimeoutExpired:
            return -1, '', 'TIMEOUT'
        except Exception as e:
            return -1, '', str(e)

    def _load_pr_data(self):
        """Load tb_script, fix_patch, and base_sha from dataset."""
        if self._loaded:
            return
        import json
        # Read from Windows Python directly
        dataset_path = r'D:\workspace\Verilog_debug\hwe-bench-main\hwe-bench-main\datasets\lowRISC__ibex.jsonl'
        with open(dataset_path, 'r', encoding='utf-8') as f:
            for line in f:
                rec = json.loads(line)
                if rec['number'] == self.pr_number:
                    self._tb_script = rec.get('tb_script', '')
                    self._fix_patch = rec.get('fix_patch', '')
                    self._base_sha = rec.get('base', {}).get('sha', '')
                    self._loaded = True
                    return
        raise ValueError(f'PR-{self.pr_number} not found in dataset')

    @property
    def tb_script(self) -> str:
        self._load_pr_data()
        return self._tb_script

    @property
    def base_sha(self) -> str:
        self._load_pr_data()
        return self._base_sha

    def setup(self) -> bool:
        """Fetch base commit and prepare tb_script. Returns True on success."""
        self._load_pr_data()
        sha = self._base_sha

        # Try local checkout first (commit might already be cached)
        rc, out, err = self._wsl_run(
            f'cd {self.IBEX_PATH} && '
            f'git checkout -f --detach {sha}',
            timeout=30
        )
        if rc != 0:
            # Fetch and retry
            rc2, _, err2 = self._wsl_run(
                f'cd {self.IBEX_PATH} && '
                f'git fetch --depth=1 origin {sha} && '
                f'git checkout -f --detach FETCH_HEAD',
                timeout=120
            )
            if rc2 != 0:
                return False

        # Write adapted tb_script
        tb = self._tb_script.replace('/home/ibex', self.IBEX_PATH)
        script_path = f'D:/workspace/Verilog_debug/_pr{self.pr_number}_tb.sh'
        with open(script_path, 'w', encoding='utf-8', newline='\n') as f:
            f.write(tb)
        return True

    def run_test(self, patch_content: str) -> Optional[str]:
        """Apply patch and run test. Returns 'PASS', 'FAIL', or None."""
        import re

        # Write patch from Windows
        patch_path = f'D:/workspace/Verilog_debug/_pr{self.pr_number}_patch.diff'
        with open(patch_path, 'w', encoding='utf-8', newline='\n') as f:
            f.write(patch_content)

        wsl_patch = f'/mnt/d/workspace/Verilog_debug/_pr{self.pr_number}_patch.diff'
        wsl_script = f'/mnt/d/workspace/Verilog_debug/_pr{self.pr_number}_tb.sh'

        cmd = (
            f'cd {self.IBEX_PATH} && '
            f'git checkout -f -- . && '
            f'git apply {wsl_patch} && '
            f'timeout {self.SIM_TIMEOUT} bash {wsl_script}'
        )

        rc, stdout, stderr = self._wsl_run(cmd, timeout=self.SIM_TIMEOUT + 30)
        combined = stdout + stderr

        # Parse HWE_BENCH_RESULTS
        match = re.search(r'TEST:\s*\S+\s*\.\.\.\s*(\w+)', combined)
        if match:
            return match.group(1).strip()

        if rc == 0:
            return 'PASS'
        return 'FAIL'


def _build_patch_from_hunks(hunks: List[Hunk]) -> str:
    """Build a unified diff from selected hunks, preserving file headers."""
    if not hunks:
        return ''

    # Group hunks by file (preserving order)
    file_order = []
    file_hunks = {}
    for h in hunks:
        if h.file not in file_hunks:
            file_hunks[h.file] = []
            file_order.append(h.file)
        file_hunks[h.file].append(h)

    parts = []
    for f in file_order:
        hunks_for_file = file_hunks[f]
        # Build file header
        header = f'diff --git a/{f} b/{f}\n--- a/{f}\n+++ b/{f}'
        parts.append(header)
        for h in hunks_for_file:
            parts.append(h.header)
            parts.append('\n'.join(h.lines))

    return '\n'.join(parts)


def _estimate_bisection_cost(n_hunks: int) -> Tuple[int, str]:
    """Estimate number of test iterations and time for bisection."""
    if n_hunks <= 1:
        return 1, '1 iteration, ~2-5 min'
    elif n_hunks <= 4:
        n_tests = n_hunks + 2  # baseline + full + individual
        return n_tests, f'{n_tests} iterations, ~{n_tests * 3}-{n_tests * 5} min'
    elif n_hunks <= 10:
        n_tests = 2 + 2 * (n_hunks.bit_length())  # baseline + full + binary search
        return n_tests, f'{n_tests} iterations, ~{n_tests * 3}-{n_tests * 5} min'
    else:
        n_tests = 2 + 3 * (n_hunks.bit_length())
        return n_tests, f'{n_tests} iterations, ~{n_tests * 5}-{n_tests * 8} min (consider B-optimized)'


def _hunk_assigns_signals(hunk: Hunk) -> Tuple[set, set]:
    """Extract assigned and referenced signals from a hunk.

    Returns: (assigned_signals, referenced_signals)
    """
    assigned = set()
    referenced = set()

    for line in hunk.lines:
        prefix, stripped = _strip_line_prefix(line)
        if prefix not in ('+', '-', ' '):
            continue
        if stripped.strip().startswith('//'):
            continue

        # Check for assignments: assign sig = rhs / sig = rhs / sig <= rhs
        m_assign = re.match(r'^\s*assign\s+(\w+)\s*(?:\[[^\]]*\])?\s*=\s*(.+?);?\s*$', stripped)
        if m_assign:
            assigned.add(m_assign.group(1))
            rhs = m_assign.group(2)
            referenced.update(extract_rhs_signals(rhs))
            continue

        m_block = re.match(r'^\s*(\w+)\s*=\s*(.+?);\s*$', stripped)
        if m_block and len(m_block.group(1)) >= 3:
            assigned.add(m_block.group(1))
            referenced.update(extract_rhs_signals(m_block.group(2)))
            continue

        m_nonblock = re.match(r'^\s*(\w+)\s*<=\s*(.+?);\s*$', stripped)
        if m_nonblock and len(m_nonblock.group(1)) >= 3:
            assigned.add(m_nonblock.group(1))
            referenced.update(extract_rhs_signals(m_nonblock.group(2)))

    return assigned, referenced


def _hunk_is_cosmetic(hunk: Hunk) -> bool:
    """Check if a hunk is purely cosmetic (whitespace, comments, formatting)."""
    has_semantic_change = False
    for line in hunk.lines:
        prefix, stripped = _strip_line_prefix(line)
        if prefix not in ('+', '-'):
            continue
        # Skip comment-only lines and whitespace-only changes
        content = stripped.strip()
        if not content or content.startswith('//') or content.startswith('/*'):
            continue
        # Check for actual logic changes
        if any(kw in content.lower() for kw in ('assign', '=', '<=', 'begin', 'end', 'case', 'if')):
            has_semantic_change = True
            break
        # Has alphanumeric content
        if re.search(r'[a-zA-Z]', content):
            has_semantic_change = True
            break
    return not has_semantic_change


def _score_hunk_essentialness(
    hunk: Hunk,
    hunk_id: str,
    assigned_signals: set,
    all_assigned: set,        # all signals assigned across all hunks
    cross_hunk_refs: set,     # signals referenced by OTHER hunks
    dut_files: List[str],     # DUT-matched fix files
    ma_signals: List[str],    # signals found by Method A/A2
    feats_probe_signals: List[str],
) -> float:
    """Score a hunk's essentialness (0.0 to 1.0).

    Higher score = more likely to be a root cause hunk.
    """
    score = 0.0

    # 1. DUT file match: +0.3
    if any(dut_file in hunk.file for dut_file in dut_files):
        score += 0.3

    # 2. Bridge hunk (defines signals used by other hunks): +0.25
    if assigned_signals & cross_hunk_refs:
        score += 0.25

    # 3. Signal overlap with Method A/A2 findings: +0.20
    if assigned_signals & set(ma_signals):
        score += 0.20

    # 4. Signal overlap with probe signals: +0.15
    if assigned_signals & set(feats_probe_signals):
        score += 0.15

    # 5. Semantic density (has actual logic changes): +0.10
    if not _hunk_is_cosmetic(hunk):
        score += 0.10

    return min(score, 1.0)


def _static_method_b(
    feat: PRFeatures,
    method_a_result: MethodAResult = None
) -> Tuple[List[str], List[str], str]:
    """Static dependency analysis to predict essential vs non-essential hunks.

    Returns: (essential_ids, nonessential_ids, reason)
    """
    hunks = feat.rtl_hunks
    if not hunks:
        return [], [], 'No RTL hunks'

    # Step 1: Extract signal assignments from each hunk
    hunk_assigns = {}    # hunk_id -> assigned_signals
    hunk_refs = {}       # hunk_id -> referenced_signals
    all_assigned = set()
    all_refs = set()

    for h in hunks:
        hid = _hunk_id(h)
        assigned, refs = _hunk_assigns_signals(h)
        hunk_assigns[hid] = assigned
        hunk_refs[hid] = refs
        all_assigned.update(assigned)
        all_refs.update(refs)

    # Step 2: Identify cross-hunk references (signals assigned by hunk A, used by hunk B)
    cross_hunk_refs = set()
    for hid_a, assigns_a in hunk_assigns.items():
        for hid_b, refs_b in hunk_refs.items():
            if hid_a != hid_b and assigns_a & refs_b:
                cross_hunk_refs.update(assigns_a & refs_b)

    # Step 3: Get signals found by Method A/A2
    ma_signals = set()
    if method_a_result:
        for chain in method_a_result.trace_chains:
            for step in chain:
                ma_signals.add(step.signal)
                ma_signals.update(step.rhs_signals)

    # Step 4: Score each hunk
    dut_files = feat.dut_matched_files
    probe_sigs = feat.test_probe_signals

    scored = []
    for h in hunks:
        hid = _hunk_id(h)
        score = _score_hunk_essentialness(
            h, hid, hunk_assigns.get(hid, set()),
            all_assigned, cross_hunk_refs,
            dut_files, list(ma_signals), probe_sigs
        )
        scored.append((hid, score))

    # Step 5: Classify
    unique_files = set(h.file for h in hunks)
    is_small_single_file = len(unique_files) == 1 and len(scored) <= 5

    reason = (f'{len(scored)} hunks scored by dependency analysis; '
              f'bridge signals: {len(cross_hunk_refs)}, '
              f'MA signals: {len(ma_signals)}')

    if is_small_single_file:
        # All hunks in a small single-file fix are necessary
        essential = [hid for hid, s in scored]
        nonessential = []
        reason += ' | single-file fix, all hunks essential'
    else:
        # Threshold: >= 0.2 = essential (relaxed from 0.3 to handle more cases)
        essential = [hid for hid, s in scored if s >= 0.2]
        nonessential = [hid for hid, s in scored if s < 0.2]

    return essential, nonessential, reason


def run_method_b(feat: PRFeatures, method_a_result: MethodAResult = None) -> MethodBResult:
    """Run Method B hunk bisection with real Verilator simulation.

    Uses local ibex source + Verilator to determine which hunks are
    essential for making the test pass.
    """
    result = MethodBResult(
        pr_number=feat.pr_number,
        num_hunks_total=len(feat.rtl_hunks),
    )

    # Skip if already covered by Method A
    if method_a_result and method_a_result.status == 'SUCCESS':
        result.status = 'SKIP_ALREADY_COVERED'
        result.error = 'Already covered by Method A'
        return result

    if len(feat.rtl_hunks) == 0:
        result.status = 'SKIP_NO_HUNKS'
        result.error = 'No RTL hunks to bisect'
        return result

    # --- Try local simulation ---
    simulator = LocalSimulator(feat.pr_number)

    # Setup: fetch commit, prepare tb_script
    print(f'  Setting up PR-{feat.pr_number} ({feat.base_sha[:8] if hasattr(feat, "base_sha") else "..."}) ...')
    if not simulator.setup():
        # Fallback to static analysis
        print(f'  Simulation setup failed, using static analysis')
        essential, nonessential, reason = _static_method_b(feat, method_a_result)
        result.status = 'STATIC_FALLBACK'
        result.essential_hunk_ids = essential
        result.nonessential_hunk_ids = nonessential
        result.estimated_cost = reason
        return result

    # Verify baseline
    full_patch = _build_patch_from_hunks(feat.rtl_hunks)
    baseline_result = simulator.run_test(full_patch)
    if baseline_result != 'PASS':
        result.status = 'ERROR_BASELINE'
        result.error = f'Full patch test returned {baseline_result}, expected PASS'
        return result

    empty_result = simulator.run_test('')
    if empty_result != 'FAIL':
        result.status = 'ERROR_BASELINE'
        result.error = f'Empty patch test returned {empty_result}, expected FAIL'
        return result

    # --- Binary exclusion bisection ---
    hunks = feat.rtl_hunks
    n = len(hunks)
    essential_indices = set()
    nonessential_indices = set()
    n_iterations = 2  # baseline + full tests

    original_order = list(range(n))

    # Phase 1: Binary exclusion
    candidate_indices = list(range(n))
    while len(candidate_indices) > 3 and n_iterations < 20:
        mid = len(candidate_indices) // 2
        exclude_group = candidate_indices[:mid]
        keep_group = candidate_indices[mid:]

        # Build patch: keep essential + keep_group, exclude the others
        patch_hunks = [hunks[i] for i in sorted(essential_indices | set(keep_group))]
        patch = _build_patch_from_hunks(patch_hunks)

        n_iterations += 1
        test_result = simulator.run_test(patch)

        if test_result == 'PASS':
            # exclude_group is unnecessary
            nonessential_indices.update(exclude_group)
            candidate_indices = keep_group
        else:
            # exclude_group contains at least one essential hunk
            candidate_indices = exclude_group

    # Phase 2: Individual testing for remaining candidates
    for idx in candidate_indices:
        if idx in essential_indices or idx in nonessential_indices:
            continue
        if n_iterations >= 20:
            break

        patch_hunks = [hunks[i] for i in sorted(essential_indices | {idx})]
        patch = _build_patch_from_hunks(patch_hunks)

        n_iterations += 1
        test_result = simulator.run_test(patch)

        if test_result == 'PASS':
            essential_indices.add(idx)
        else:
            nonessential_indices.add(idx)

    # --- Results ---
    result.status = 'SUCCESS'
    result.num_iterations = n_iterations
    result.essential_hunk_ids = [_hunk_id(hunks[i]) for i in sorted(essential_indices)]
    result.nonessential_hunk_ids = [_hunk_id(hunks[i]) for i in sorted(nonessential_indices)]
    result.estimated_cost = f'{n_iterations} iterations'

    return result


def run_method_b_on_all(
    results: List[PRFeatures],
    method_a_results: List[MethodAResult]
) -> List[MethodBResult]:
    """Run Method B on PRs not covered by Method A."""
    b_results = []
    for feat in results:
        ma = next((r for r in method_a_results if r.pr_number == feat.pr_number), None)
        mb = run_method_b(feat, ma)
        b_results.append(mb)
    return b_results


# ============================================================
# Main Pipeline
# ============================================================

def run_orchestrator(dataset_path: str, run_method_a: bool = True,
                    run_method_b: bool = True) -> tuple:
    """Run full orchestrator on all PRs in a JSONL dataset.

    Step 0: Feature extraction
    Step 1: Routing
    Step 2: Method A signal tracing (with integrated A2 fallback)
    Step 3: Method B hunk bisection (with Docker simulation)

    Returns: (pr_features, method_a_results, method_b_results)
    """
    results = []

    with open(dataset_path, 'r', encoding='utf-8') as f:
        for line in f:
            rec = json.loads(line)

            # Step 0: Extract features
            feat = extract_features(rec)

            # Step 1: Route
            feat = route(feat)

            results.append(feat)

    # Step 2: Method A signal tracing (A2 fallback built-in)
    ma_results = []
    if run_method_a:
        ma_results = run_method_a_on_all(results)

    # Step 3: Method B bisection (for PRs not covered by Method A)
    mb_results = []
    if run_method_b:
        mb_results = run_method_b_on_all(results, ma_results)

    return results, ma_results, mb_results


# ============================================================
# Export to Excel
# ============================================================

def export_to_excel(results: List[PRFeatures], output_path: str,
                    method_a_results: List[MethodAResult] = None):
    """Export orchestrator results to Excel with detailed sheets."""
    if not HAS_OPENPYXL:
        print("openpyxl not installed. Install with: pip install openpyxl")
        print("Falling back to CSV...")
        export_to_csv(results, output_path.replace('.xlsx', '.csv'))
        return
        return

    wb = openpyxl.Workbook()

    # ========================
    # Sheet 1: 路由总览
    # ========================
    ws1 = wb.active
    ws1.title = "路由总览"

    headers1 = [
        'PR', 'Title', 'Fix RTL Files', 'DUT Modules',
        'Probe in Fix', 'DUT Match Fix', 'Full Chip',
        'Hier Probe', 'Route Method', 'Confidence', 'Route Reason'
    ]
    _write_header(ws1, headers1)

    color_map = {
        'HIGH': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
        'MEDIUM': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
        'LOW': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
        'EXCLUDE': PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid'),
    }
    method_fill = {
        'Method A': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
        'Method A+B': PatternFill(start_color='BDD7EE', end_color='BDD7EE', fill_type='solid'),
        'Method B': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
        'Method B-optimized': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
    }

    for feat in sorted(results, key=lambda x: x.pr_number):
        row = [
            feat.pr_number,
            feat.pr_title[:100],
            f"{feat.fix_rtl_file_count} files",
            ', '.join(feat.test_dut_modules[:3]) if feat.test_dut_modules else '(none)',
            'YES' if feat.probe_in_fix else 'NO',
            'YES' if feat.dut_matches_fix else 'NO',
            'YES' if feat.test_is_full_chip else 'NO',
            'YES' if feat.test_has_hierarchical_probe else 'NO',
            feat.route_method,
            feat.route_confidence,
            feat.route_reason[:120],
        ]
        ws1.append(row)
        row_idx = ws1.max_row
        # Color confidence column
        fill = color_map.get(feat.route_confidence)
        if fill:
            ws1.cell(row=row_idx, column=10).fill = fill
        # Color method column
        mfill = method_fill.get(feat.route_method)
        if mfill:
            ws1.cell(row=row_idx, column=9).fill = mfill

    _auto_width(ws1)

    # ========================
    # Sheet 2: 特征详情
    # ========================
    ws2 = wb.create_sheet("特征详情")

    headers2 = [
        'PR', 'Title',
        'All Modified Files', 'RTL Fix Files',
        'DUT Modules', 'Probe Signals',
        'Full Chip', 'Hier Probe', 'Probe in Fix Signals',
        'DUT Matched Fix Files',
        'Route Method', 'Route Reason', 'Route Params'
    ]
    _write_header(ws2, headers2)

    for feat in sorted(results, key=lambda x: x.pr_number):
        row = [
            feat.pr_number,
            feat.pr_title[:120],
            ', '.join(feat.fix_rtl_files),
            f"({feat.fix_rtl_file_count}) " + ', '.join(feat.fix_rtl_files),
            ', '.join(feat.test_dut_modules) if feat.test_dut_modules else '(none)',
            ', '.join(feat.test_probe_signals[:15]) if feat.test_probe_signals else '(none)',
            'YES' if feat.test_is_full_chip else 'NO',
            'YES' if feat.test_has_hierarchical_probe else 'NO',
            ', '.join(feat.probe_in_fix_signals),
            ', '.join(feat.dut_matched_files),
            feat.route_method,
            feat.route_reason,
            str(feat.route_params)[:200],
        ]
        ws2.append(row)

    _auto_width(ws2)

    # ========================
    # Sheet 3: 统计摘要
    # ========================
    ws3 = wb.create_sheet("统计摘要")

    total = len(results)
    method_counts = {}
    confidence_counts = {}
    for feat in results:
        method_counts[feat.route_method] = method_counts.get(feat.route_method, 0) + 1
        confidence_counts[feat.route_confidence] = confidence_counts.get(feat.route_confidence, 0) + 1

    ws3.append(['路由方法分布'])
    for method, count in sorted(method_counts.items(), key=lambda x: -x[1]):
        ws3.append([method, count, f'{count/total*100:.1f}%'])

    ws3.append([])
    ws3.append(['置信度分布'])
    for conf, count in sorted(confidence_counts.items()):
        ws3.append([conf, count, f'{count/total*100:.1f}%'])

    ws3.append([])
    ws3.append(['特征统计'])
    ws3.append(['单文件 fix', sum(1 for f in results if f.fix_rtl_file_count == 1)])
    ws3.append(['2-3 文件 fix', sum(1 for f in results if 2 <= f.fix_rtl_file_count <= 3)])
    ws3.append(['4-7 文件 fix', sum(1 for f in results if 4 <= f.fix_rtl_file_count <= 7)])
    ws3.append(['≥8 文件 fix', sum(1 for f in results if f.fix_rtl_file_count >= 8)])
    ws3.append(['probe_in_fix=YES', sum(1 for f in results if f.probe_in_fix)])
    ws3.append(['dut_matches_fix=YES', sum(1 for f in results if f.dut_matches_fix)])
    ws3.append(['全芯片 DUT', sum(1 for f in results if f.test_is_full_chip)])
    ws3.append(['层次化 probe', sum(1 for f in results if f.test_has_hierarchical_probe)])

    _auto_width(ws3)

    # ========================
    # Sheet 4: Method A 信号追踪结果
    # ========================
    if method_a_results:
        ws4 = wb.create_sheet("MethodA结果")

        headers4 = [
            'PR', 'Method A Status', 'A2 Used', 'Route Method',
            'Hunks Found', 'Total Hunks', 'Coverage %',
            'Depth', 'Stop Reason',
            'Root Cause Hunk IDs', 'Trace Chains Summary',
            'Probe Signals in Fix',
        ]
        _write_header(ws4, headers4)

        ma_status_fill = {
            'SUCCESS': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
            'SUCCESS (A2)': PatternFill(start_color='BDD7EE', end_color='BDD7EE', fill_type='solid'),
            'PARTIAL_TRACE': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
            'NO_PROBE_IN_FIX': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
            'NO_ASSIGNMENT': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
            'NO_RTL_HUNKS': PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid'),
        }

        # Build lookup for route method
        route_map = {}
        for feat in results:
            route_map[feat.pr_number] = feat.route_method

        for ma in sorted(method_a_results, key=lambda x: x.pr_number):
            # Build trace summary
            trace_summaries = []
            for chain in ma.trace_chains:
                chain_desc = []
                for step in chain:
                    if step.action == 'CONTINUE_FORWARD':
                        chain_desc.append(f"{step.signal}→{step.rhs_signals[0] if step.rhs_signals else '?'}")
                    elif step.action == 'FOUND_ROOT':
                        chain_desc.append(f"{step.signal}[ROOT]")
                    elif step.action.startswith('STOP'):
                        chain_desc.append(f"{step.signal}[{step.action}]")
                    else:
                        chain_desc.append(step.signal)
                trace_summaries.append(' | '.join(chain_desc))

            coverage = f"{ma.num_hunks_found / ma.num_hunks_total * 100:.0f}%" if ma.num_hunks_total > 0 else 'N/A'
            route = route_map.get(ma.pr_number, '')

            # Get probe signals in fix from feat
            probe_sigs = ''
            for feat in results:
                if feat.pr_number == ma.pr_number:
                    probe_sigs = ', '.join(feat.probe_in_fix_signals[:5])
                    break

            row = [
                ma.pr_number,
                'SUCCESS (A2)' if (ma.status == 'SUCCESS' and ma.a2_used) else ma.status,
                'YES' if ma.a2_used else '',
                route,
                ma.num_hunks_found,
                ma.num_hunks_total,
                coverage,
                ma.max_trace_depth,
                ma.stop_reason[:100],
                ', '.join([hid.split('::')[1][:40] for hid in ma.root_cause_hunk_ids[:5]]),
                '; '.join(trace_summaries[:3])[:200],
                probe_sigs,
            ]
            ws4.append(row)
            row_idx = ws4.max_row
            status_for_fill = 'SUCCESS (A2)' if (ma.status == 'SUCCESS' and ma.a2_used) else ma.status
            fill = ma_status_fill.get(status_for_fill)
            if fill:
                ws4.cell(row=row_idx, column=2).fill = fill

        _auto_width(ws4)

        # ========================
        # Sheet 5: Method A 统计
        # ========================
        ws5 = wb.create_sheet("MethodA统计")

        total = len(method_a_results)
        status_counts = {}
        for ma in method_a_results:
            status_counts[ma.status] = status_counts.get(ma.status, 0) + 1

        ws5.append(['Method A 状态分布'])
        ws5.append([])
        for status, count in sorted(status_counts.items(), key=lambda x: -x[1]):
            ws5.append([status, count, f'{count/total*100:.1f}%'])

        ws5.append([])
        ws5.append(['覆盖详情'])

        # By route method
        ws5.append([])
        ws5.append(['按路由方法交叉统计'])
        ws5.append(['Route Method', 'SUCCESS', 'PARTIAL', 'NO_PROBE', 'NO_ASSIGN'])
        route_ma_stats = {}
        for ma in method_a_results:
            route = route_map.get(ma.pr_number, '?')
            if route not in route_ma_stats:
                route_ma_stats[route] = {'SUCCESS': 0, 'PARTIAL_TRACE': 0, 'NO_PROBE_IN_FIX': 0, 'NO_ASSIGNMENT': 0, 'NO_RTL_HUNKS': 0}
            route_ma_stats[route][ma.status] = route_ma_stats[route].get(ma.status, 0) + 1
        for route, counts in sorted(route_ma_stats.items()):
            ws5.append([route, counts.get('SUCCESS', 0), counts.get('PARTIAL_TRACE', 0),
                       counts.get('NO_PROBE_IN_FIX', 0), counts.get('NO_ASSIGNMENT', 0)])

        ws5.append([])
        ws5.append(['Trace Depth 分布'])
        depths = [ma.max_trace_depth for ma in method_a_results if ma.status == 'SUCCESS']
        if depths:
            ws5.append([f'Max depth: {max(depths)}, Avg depth: {sum(depths)/len(depths):.1f}'])

        ws5.append([])
        ws5.append(['Method A 适用性总结'])
        method_a_applicable = sum(1 for ma in method_a_results if ma.status == 'SUCCESS')
        ws5.append([f'Method A 成功 (SUCCESS): {method_a_applicable}/{total} ({method_a_applicable/total*100:.1f}%)'])
        partial = sum(1 for ma in method_a_results if ma.status == 'PARTIAL_TRACE')
        ws5.append([f'Method A 部分追踪 (PARTIAL): {partial}/{total} ({partial/total*100:.1f}%)'])
        no_probe = sum(1 for ma in method_a_results if ma.status == 'NO_PROBE_IN_FIX')
        ws5.append([f'Method A 不适用 (NO_PROBE): {no_probe}/{total} ({no_probe/total*100:.1f}%)'])
        no_assign = sum(1 for ma in method_a_results if ma.status == 'NO_ASSIGNMENT')
        ws5.append([f'Method A 无赋值 (NO_ASSIGN): {no_assign}/{total} ({no_assign/total*100:.1f}%)'])

        _auto_width(ws5)

    wb.save(output_path)
    print(f"Excel saved to: {output_path}")


def export_to_csv(results: List[PRFeatures], output_path: str):
    """Fallback CSV export."""
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write('PR,Title,FixRTLFiles,DUTModules,ProbeInFix,DUTMatchFix,FullChip,'
                'HierProbe,RouteMethod,Confidence,RouteReason\n')
        for feat in sorted(results, key=lambda x: x.pr_number):
            f.write(f'{feat.pr_number},"{feat.pr_title[:80]}",{feat.fix_rtl_file_count},'
                    f'"{",".join(feat.test_dut_modules[:3])}",{feat.probe_in_fix},{feat.dut_matches_fix},'
                    f'{feat.test_is_full_chip},{feat.test_has_hierarchical_probe},'
                    f'{feat.route_method},{feat.route_confidence},"{feat.route_reason[:100]}"\n')
    print(f"CSV saved to: {output_path}")


def _write_header(ws, headers):
    """Write styled header row."""
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(color='FFFFFF', bold=True, size=11)
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    ws.freeze_panes = 'A2'


def _auto_width(ws):
    """Auto-fit column widths."""
    for col in range(1, ws.max_column + 1):
        max_len = 0
        for row in range(1, min(ws.max_row + 1, 50)):
            val = ws.cell(row=row, column=col).value
            if val:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col)].width = min(max_len + 2, 60)


# ============================================================
# CLI
# ============================================================

if __name__ == '__main__':
    import sys
    dataset = r'D:\workspace\Verilog_debug\hwe-bench-main\hwe-bench-main\datasets\lowRISC__ibex.jsonl'
    output = r'D:\workspace\Verilog_debug\汇报总结\orchestrator_results.xlsx'

    if len(sys.argv) > 1:
        dataset = sys.argv[1]
    if len(sys.argv) > 2:
        output = sys.argv[2]

    print(f'Loading dataset: {dataset}')
    results, ma_results, mb_results = run_orchestrator(dataset, run_method_a=True, run_method_b=False)
    print(f'Processed {len(results)} PRs')

    # ============================================================
    # Clean output: root cause file, signal, line
    # ============================================================
    import os as _os

    print()
    print(f'{"PR":>4}  {"根因文件":<32s} {"根因信号":<28s} {"根因行号(buggy)":<20s} {"方法":6s}')
    print('-' * 100)

    for ma in sorted(ma_results, key=lambda x: x.pr_number):
        pr = ma.pr_number

        if ma.status == 'SUCCESS' and ma.root_cause_hunk_ids:
            files = set()
            signals = set()
            line_ranges = set()

            for chain in ma.trace_chains:
                for step in chain:
                    if step.action in ('FOUND_ROOT', 'CONTINUE_FORWARD', 'STOP_COMPLEX', 'STOP_REGISTER'):
                        if '::' in step.hunk_id:
                            files.add(step.hunk_id.split('::')[0])
                        if step.signal and 'no assignment' not in step.line_text:
                            signals.add(step.signal)

            feat = next((r for r in results if r.pr_number == pr), None)
            if feat:
                for h in feat.rtl_hunks:
                    if _hunk_id(h) in ma.root_cause_hunk_ids:
                        line_ranges.add(f'{h.line_start_old}-{h.line_start_old + h.line_count_old - 1}')

            f_str = ', '.join(sorted(files)[:2]) if files else '?'
            s_str = ', '.join(sorted(signals)[:4]) if signals else '?'
            l_str = ', '.join(sorted(line_ranges)[:3]) if line_ranges else '?'
            m_str = 'A+A2' if ma.a2_used else 'A'

            print(f'PR-{pr:<3} {f_str:<32s} {s_str:<28s} {l_str:<20s} {m_str}')

        elif ma.status == 'NO_PROBE_IN_FIX':
            feat = next((r for r in results if r.pr_number == pr), None)
            files = sorted(set(_os.path.basename(h.file) for h in feat.rtl_hunks)) if feat else ['?']
            print(f'PR-{pr:<3} {files[0][:32]:32s} (probe不在fix中)          (→ Method B)          B')

        elif ma.status == 'PARTIAL_TRACE':
            feat = next((r for r in results if r.pr_number == pr), None)
            files = sorted(set(_os.path.basename(h.file) for h in feat.rtl_hunks)) if feat else ['?']
            print(f'PR-{pr:<3} {files[0][:32]:32s} (在fix中但无赋值)          (→ Method B)          B')

    succ = sum(1 for ma in ma_results if ma.status == 'SUCCESS')
    partial = sum(1 for ma in ma_results if ma.status == 'PARTIAL_TRACE')
    no_probe = sum(1 for ma in ma_results if ma.status == 'NO_PROBE_IN_FIX')
    a2c = sum(1 for ma in ma_results if ma.a2_used)
    print()
    print(f'Method A: {succ}/35 ({succ/35*100:.0f}%) — 其中 A2 贡献 {a2c} 个')
    print(f'→ Method B 目标: {partial + no_probe}/35')

    export_to_excel(results, output, ma_results)
