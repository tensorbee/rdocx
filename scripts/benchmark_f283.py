#!/usr/bin/env python3
"""Exact Issue445 workloads with authenticated final-context admission.
Preparation self-tests never import or execute the product or measure time.
"""
import argparse
import ast
import contextlib
import hashlib
import importlib
import importlib.metadata
import io
import json
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import sysconfig
import zipfile
import xml.etree.ElementTree as ET

ORIGINAL_CASE1 = '"""Case 1: Cell.text, Cell.vertical_alignment and Cell.shading cost grows with the body.\n\nBuilds its own input: a body of N paragraphs, then one 20 x 5 table whose 100 cells are set.\nPASS when each setter costs under 1 ms per call at 2000 paragraphs and at most 1.5 times its empty-body cost\n(plus 0.05 ms, as timings that small are noise).\n"""\nimport platform\nfrom importlib.metadata import version\nimport sys\nimport time\n\nimport rdocx\n\nprint(f"rdocx {version(\'rdocx\')}, Python {platform.python_version()}, {platform.system()} {platform.machine()}")\nSETTERS = {\n    "Cell.text": lambda cell: setattr(cell, "text", "12.50"),\n    "Cell.vertical_alignment": lambda cell: setattr(\n        cell, "vertical_alignment", rdocx.WD_CELL_VERTICAL_ALIGNMENT.CENTER\n    ),\n    "Cell.shading": lambda cell: setattr(cell, "shading", "D9E2F3"),\n}\ncosts = {name: {} for name in SETTERS}\nfor body in (0, 500, 2000):\n    doc = rdocx.Document()\n    for index in range(body):\n        doc.add_paragraph(f"Body paragraph {index} with some text in it to look like a report.")\n    table = doc.add_table(20, 5)\n    cells = [table.cell(row, column) for row in range(20) for column in range(5)]\n    for name, setter in SETTERS.items():\n        started = time.perf_counter()\n        for cell in cells:\n            setter(cell)\n        costs[name][body] = 1000 * (time.perf_counter() - started) / len(cells)\nfailed = False\nfor name, cost in costs.items():\n    ok = cost[2000] < 1.0 and cost[2000] <= 1.5 * cost[0] + 0.05\n    failed |= not ok\n    print(f"{\'PASS\' if ok else \'FAIL\'} {name}: "\n          + ", ".join(f"{cost[body]:.2f} ms at {body}" for body in cost)\n          + f" paragraphs (x{cost[2000] / cost[0]:.1f})")\nsys.exit(1 if failed else 0)\n'
ORIGINAL_CASE2 = '"""Case 2: Document.open + try_replace_text + save in Python costs about twice `rdocx replace`.\n\nBuilds its own input: 4000 paragraphs of three runs each, "water" in every fourth one.\nRun with RDOCX_CLI set to the rdocx CLI of the same build.\nPASS when the Python total (open, replace, save) is at most 1.2 times the CLI\'s time, process start included.\n"""\nimport os\nimport platform\nfrom importlib.metadata import version\nimport subprocess\nimport sys\nimport tempfile\nimport time\n\nimport rdocx\n\nprint(f"rdocx {version(\'rdocx\')}, Python {platform.python_version()}, {platform.system()} {platform.machine()}")\ncli = os.environ.get("RDOCX_CLI", "rdocx")\nwith tempfile.TemporaryDirectory() as folder:\n    doc = rdocx.Document()\n    for index in range(4000):\n        paragraph = doc.add_paragraph()\n        paragraph.add_run(f"Section {index}: ").font.bold = True\n        paragraph.add_run("the plant treats " + ("water" if index % 4 == 0 else "air") + " for the town, ")\n        paragraph.add_run("as the report explains.").font.italic = True\n    source = os.path.join(folder, "in.docx")\n    doc.save(source)\n    python, command = [], []\n    for trial in range(3):\n        t0 = time.perf_counter()\n        doc = rdocx.Document.open(source)\n        t1 = time.perf_counter()\n        count = doc.try_replace_text("water", "WATER")\n        t2 = time.perf_counter()\n        doc.save(os.path.join(folder, f"py{trial}.docx"))\n        t3 = time.perf_counter()\n        python.append((t3 - t0, t1 - t0, t2 - t1, t3 - t2))\n        started = time.perf_counter()\n        subprocess.run([cli, "replace", source, "-p", "water", "-v", "WATER",\n                        "-o", os.path.join(folder, f"cli{trial}.docx")], check=True, capture_output=True)\n        command.append(time.perf_counter() - started)\ntotal, opened, replaced, saved = min(python)\nbest_cli = min(command)\nok = total <= 1.2 * best_cli\nprint(f"{\'PASS\' if ok else \'FAIL\'} {count} replaced: Python open {opened:.2f} s + replace {replaced:.2f} s "\n      f"+ save {saved:.2f} s = {total:.2f} s; CLI {best_cli:.2f} s (x{total / best_cli:.1f})")\nsys.exit(0 if ok else 1)\n'
PINS = {'case1': '81d82e4620df39832a027d55cb475c6863e35e729da61646c2c7eb970a1e983a',
        'case2': '4e13939a43630495d9397d85ae985cdf2a597a4488c4ac822033d6c900ea0841'}


def sha(path):
    with Path(path).open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def require(condition, message):
    if not condition:
        raise RuntimeError(message)


def atomic_bytes(path, payload):
    path = Path(path)
    require(not path.exists(), 'Refuse report overwrite: ' + str(path))
    temp = path.with_suffix(path.suffix + '.partial')
    created = False
    try:
        stream = temp.open('xb')
        created = True
        with stream:
            stream.write(payload)
        os.link(temp, path)
    finally:
        if created:
            temp.unlink(missing_ok=True)


def atomic_json(path, value):
    atomic_bytes(path, (json.dumps(value, indent=2, allow_nan=False) + '\n').encode('utf-8'))


def flat_score(empty, large):
    return large < 1.0 and large <= 1.5 * empty + 0.05


def pair_score(python, command):
    require(len(python) == len(command) == 3, 'Need all three paired trials')
    best_python, best_cli = min(python), min(command)
    return {'python_tuple': best_python, 'cli_seconds': best_cli,
            'pass': best_python[0] <= 1.2 * best_cli}


def host_facts():
    return {'system': platform.system(), 'machine': platform.machine(),
            'implementation': platform.python_implementation(),
            'version': list(sys.version_info[:3]), 'sysconfig_platform': sysconfig.get_platform(),
            'executable': str(Path(sys.executable).resolve()), 'executable_sha256': sha(sys.executable)}


def admit_host(facts):
    require(facts['system'] == 'Linux' and facts['machine'] == 'x86_64'
            and facts['implementation'] == 'CPython' and facts['version'][:2] == [3, 12]
            and facts['sysconfig_platform'] == 'linux-x86_64',
            'Requires native Linux x86_64 CPython3.12; no timing permitted')


def checked_file(record):
    path = Path(record['path'])
    require(path.is_absolute() and path.is_file(), 'Missing absolute file: ' + str(path))
    require(sha(path) == record['sha256'], 'File identity mismatch: ' + str(path))
    return path


def check_no_compilers():
    output = subprocess.check_output(['ps', '-eo', 'comm='], text=True)
    forbidden = {'cargo', 'rustc', 'cc', 'clang', 'clang++', 'gcc', 'g++', 'maturin', 'ninja'}
    require(not any(Path(line.strip()).name in forbidden for line in output.splitlines()),
            'Compiler/build process present; exclusive timing host required')
    return {'process_snapshot_sha256': hashlib.sha256(output.encode()).hexdigest(),
            'no_named_compiler_observed': True}


def authenticate(proof, artifact, import_product):
    facts = host_facts()
    admit_host(facts)
    require(proof['schema'] == 'f283-root-approved-final-input-v1', 'Unknown proof schema')
    require(proof['reviewed_scope'] == 'F283 final Linux release gates'
            and proof['native_execution'] is True and proof['exclusive_host_reservation'],
            'Missing reviewed native/exclusive-host producer evidence')
    require(proof['runner_sha256'] == sha(__file__), 'Runner source mismatch')
    require(proof['interpreter_sha256'] == facts['executable_sha256'], 'Interpreter mismatch')
    repo = Path(proof['source_root'])
    require(repo.is_absolute(), 'Source root must be absolute')
    head = subprocess.check_output(['git', '-C', str(repo), 'rev-parse', 'HEAD'], text=True).strip()
    require(head == proof['source_commit'], 'Source HEAD differs from reviewed build source')
    require(not subprocess.check_output(['git', '-C', str(repo), 'status', '--porcelain']),
            'Final source must be clean')
    manifest_path = checked_file(proof['source_manifest'])
    inputs = json.loads(manifest_path.read_text())
    require(isinstance(inputs, dict) and inputs, 'Empty source input manifest')
    for name, digest in inputs.items():
        require(not Path(name).is_absolute() and '..' not in Path(name).parts, 'Unsafe source path')
        require(sha(repo / name) == digest, 'Source input mismatch: ' + name)
    wheel, cli = checked_file(proof['wheel']), checked_file(proof['cli'])
    require(cli.read_bytes()[:5] == b'\x7fELF\x02' and int.from_bytes(cli.read_bytes()[18:20], 'little') == 62,
            'CLI must be native x86_64 ELF64')
    for kind in ['wheel', 'cli']:
        require(proof['build_mode_source_attestation_accepted'] is True, 'Build-mode/source attestation still pending Root review')
        require(proof['build_receipts'][kind]['sha256'] == proof['approved_build_attestation_sha256'][kind],
                'Producer receipt not independently pinned by Root-approved input')
        receipt = json.loads(checked_file(proof['build_receipts'][kind]).read_text())
        expected_build = proof['approved_build_configurations'][kind]
        require(all(receipt[key] == expected_build[key] for key in ['argv', 'environment', 'profile', 'toolchain']),
                'Build configuration differs from Root-approved actual producer evidence')
        require(receipt['kind'] == kind and receipt['source_commit'] == head
                and receipt['source_manifest_sha256'] == proof['source_manifest']['sha256']
                and receipt['artifact_sha256'] == proof[kind]['sha256']
                and receipt['target'] == 'x86_64-unknown-linux-gnu'
                and receipt['child_exit'] == 0, 'Build receipt source/artifact mismatch: ' + kind)
        require('--release' in receipt['argv'] and '--locked' in receipt['argv']
                and receipt['profile']['name'] == 'release'
                and receipt['profile']['debug_assertions'] is False
                and receipt['profile']['overflow_checks'] is False
                and str(receipt['profile']['opt_level']) == '3'
                and receipt['toolchain'] and receipt['environment'],
                'Release configuration not proved: ' + kind)
    with zipfile.ZipFile(wheel) as archive:
        metadata = [n for n in archive.namelist() if n.endswith('.dist-info/WHEEL')]
        require(len(metadata) == 1, 'Ambiguous wheel metadata')
        tags = [line[5:] for line in archive.read(metadata[0]).decode().splitlines() if line.startswith('Tag: ')]
        require(any(t.startswith('cp39-abi3-') and t.endswith('x86_64') and 'linux' in t for t in tags),
                'Wrong release wheel ABI/platform')
        distribution = importlib.metadata.distribution('rdocx')
        payload = [n for n in archive.namelist() if n.startswith('rdocx/') and not n.endswith('/')]
        require(payload and any(n.endswith('.so') for n in payload), 'Missing wheel package payload')
        for name in payload:
            installed = Path(distribution.locate_file(name)).resolve()
            require(installed.read_bytes() == archive.read(name), 'Installed wheel payload mismatch: ' + name)
        extension = [n for n in payload if n.endswith('.so')]
        require(len(extension) == 1, 'Ambiguous extension')
        extension_path = Path(distribution.locate_file(extension[0])).resolve()
    # Import happens only after host, reviewed build proof and installed bytes qualify.
    product = importlib.import_module('rdocx') if import_product else sys.modules['rdocx']
    require(Path(product.__file__).resolve() == Path(distribution.locate_file('rdocx/__init__.py')).resolve(),
            'Public import shadows installed package')
    require(any(getattr(module, '__file__', None) and Path(module.__file__).resolve() == extension_path
                for module in list(sys.modules.values())), 'Loaded extension differs from authenticated wheel')
    artifact.update({'host': facts, 'source_commit': head, 'wheel_sha256': sha(wheel),
                     'cli_sha256': sha(cli), 'extension_sha256': sha(extension_path),
                     'rdocx_version': distribution.version, 'wheel_tags': tags,
                     'build_proof_boundary': 'Caller-pinned reviewed producer receipts, not filename inference',
                     'compiler_check': check_no_compilers()})
    return product, str(cli)


class Instrument(ast.NodeTransformer):
    def visit_BinOp(self, node):
        self.generic_visit(node)
        if (isinstance(node.left, ast.Call) and ast.unparse(node.left) == 'time.perf_counter()'
                and isinstance(node.op, ast.Sub) and isinstance(node.right, ast.Name)
                and node.right.id == 'started'):
            return ast.NamedExpr(target=ast.Name(id='_f283_elapsed', ctx=ast.Store()), value=node)
        return node

    def visit_For(self, node):
        self.generic_visit(node)
        if isinstance(node.target, ast.Name) and node.target.id == 'body':
            node.body.append(ast.parse('_f283_correctness(body, cells)').body[0])
        return node

    def visit_Assign(self, node):
        self.generic_visit(node)
        if ast.unparse(node.targets[0]) == 'costs[name][body]':
            return [node, ast.parse('_f283_sample(body, name, _f283_elapsed, costs[name][body])').body[0]]
        return node

    def visit_Expr(self, node):
        self.generic_visit(node)
        if not isinstance(node.value, ast.Call):
            return node
        call = node.value
        callee = ast.unparse(call.func)
        if callee == 'sys.exit':
            return ast.Assign(targets=[ast.Name(id='_f283_gate_exit', ctx=ast.Store())], value=call.args[0])
        if callee == 'doc.save' and ast.unparse(call.args[0]) == 'source':
            return [node, ast.parse('_f283_source(source)').body[0]]
        if callee == 'command.append':
            return [node, ast.parse('_f283_trial(trial, count, python[-1], command[-1], (t0, t1, t2, t3), folder)').body[0]]
        return node


class Strip(ast.NodeTransformer):
    def visit_Expr(self, node):
        if isinstance(node.value, ast.Call) and ast.unparse(node.value.func).startswith('_f283_'):
            return None
        return self.generic_visit(node)

    def visit_NamedExpr(self, node):
        require(node.target.id.startswith('_f283_'), 'Unexpected inserted expression')
        return self.visit(node.value)

    def visit_Assign(self, node):
        if isinstance(node.targets[0], ast.Name) and node.targets[0].id == '_f283_gate_exit':
            return ast.Expr(value=ast.Call(func=ast.Attribute(value=ast.Name(id='sys', ctx=ast.Load()), attr='exit', ctx=ast.Load()), args=[node.value], keywords=[]))
        return self.generic_visit(node)


def transformed(source):
    original = ast.parse(source)
    instrumented = ast.fix_missing_locations(Instrument().visit(ast.parse(source)))
    stripped = ast.fix_missing_locations(Strip().visit(ast.parse(ast.unparse(instrumented))))
    require(ast.dump(original) == ast.dump(stripped), 'Instrumentation changed original sampler/workload AST')
    return instrumented


def self_test():
    require('rdocx' not in sys.modules, 'Self-tests must not import product')
    checks = {}
    checks['flat_inclusive_relative'] = flat_score(0.1, 1.5 * 0.1 + 0.05)
    checks['flat_above_relative_refused'] = not flat_score(0.1, 0.20000001)
    checks['flat_absolute_one_refused'] = not flat_score(1, 1)
    checks['case2_inclusive'] = pair_score([(1.2, .3, .4, .5)] * 3, [1, 2, 3])['pass']
    checks['case2_above_refused'] = not pair_score([(1.20001, .3, .4, .50001)] * 3, [1, 2, 3])['pass']
    tuples = [(6, 1, 4, 1), (5, 3, 1, 1), (5, 2, 2, 1)]
    checks['lexicographic_whole_tuple'] = pair_score(tuples, [7, 4, 8])['python_tuple'] == (5, 2, 2, 1)
    checks['cli_independent_minimum'] = pair_score(tuples, [7, 4, 8])['cli_seconds'] == 4
    try:
        pair_score(tuples[:2], [1, 2])
        checks['partial_trials_refused'] = False
    except RuntimeError:
        checks['partial_trials_refused'] = True
    try:
        admit_host({'system': 'Darwin', 'machine': 'arm64', 'implementation': 'CPython', 'version': [3, 12], 'sysconfig_platform': 'macosx'})
        checks['wrong_host_refused'] = False
    except RuntimeError:
        checks['wrong_host_refused'] = True
    for name, source in [('case1', ORIGINAL_CASE1), ('case2', ORIGINAL_CASE2)]:
        checks[name + '_pinned_bytes'] = hashlib.sha256(source.encode()).hexdigest() == PINS[name]
        transformed(source)
        checks[name + '_strip_ast_equivalent'] = True
    checks.update(source_shape_self_test())
    require(all(checks.values()), 'Synthetic self-test failed')
    return {'scope': 'Synthetic data and AST only. No product import, execution or timing.',
            'preparation_interpreter': sys.version, 'product_imported': 'rdocx' in sys.modules, 'checks': checks}


def verify_case2_source(package):
    """Independent untimed OOXML geometry check; never normalizes the input."""
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    with zipfile.ZipFile(package) as archive:
        require(archive.namelist().count('word/document.xml') == 1, 'Ambiguous source document part')
        document = ET.fromstring(archive.read('word/document.xml'))
    require(document.tag == w + 'document', 'Wrong source document root')
    bodies = document.findall(w + 'body')
    require(len(bodies) == 1, 'Source must have one direct body')
    children = list(bodies[0])
    paragraphs = [child for child in children if child.tag == w + 'p']
    require(len(paragraphs) == 4000, 'Source must have exactly 4000 direct paragraphs')
    require(all(child.tag == w + 'p' for child in children)
            or len(children) == 4001 and children[-1].tag == w + 'sectPr'
            and all(child.tag == w + 'p' for child in children[:-1]),
            'Unexpected source body placement')

    def enabled(run, property_name):
        properties = run.findall(w + 'rPr')
        require(len(properties) <= 1, 'Duplicate source run properties')
        values = properties[0].findall(w + property_name) if properties else []
        return len(values) == 1 and values[0].get(w + 'val', 'true') in {'true', '1', 'on'}

    water = 0
    for index, paragraph in enumerate(paragraphs):
        require(all(child.tag in {w + 'pPr', w + 'r'} for child in paragraph), 'Non-direct source run placement')
        runs = paragraph.findall(w + 'r')
        require(len(runs) == 3, 'Source paragraph must have three direct runs')
        expected = [f'Section {index}: ',
                    'the plant treats ' + ('water' if index % 4 == 0 else 'air') + ' for the town, ',
                    'as the report explains.']
        observed_texts = []
        for run, text in zip(runs, expected):
            require(all(child.tag in {w + 'rPr', w + 't'} for child in run), 'Unexpected source run content')
            actual = ''.join(child.text or '' for child in run.findall(w + 't'))
            observed_texts.append(actual)
            require(actual == text, 'Source run text or placement differs at paragraph ' + str(index))
        require(enabled(runs[0], 'b'), 'Source first run is not bold')
        require(enabled(runs[2], 'i'), 'Source third run is not italic')
        water += 'water' in observed_texts[1]
    require(water == 1000, 'Source must have exactly 1000 water-bearing middle runs')
    return {'direct_paragraphs': 4000, 'direct_runs_per_paragraph': 3,
            'bold_first_runs': 4000, 'italic_third_runs': 4000,
            'water_bearing_middle_runs': water, 'all_expected_text_and_placement': True}


def source_shape_self_test():
    w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    document = ET.Element(w + 'document')
    body = ET.SubElement(document, w + 'body')
    for index in range(4000):
        paragraph = ET.SubElement(body, w + 'p')
        for position, text in enumerate([f'Section {index}: ', 'the plant treats ' + ('water' if index % 4 == 0 else 'air') + ' for the town, ', 'as the report explains.']):
            run = ET.SubElement(paragraph, w + 'r')
            if position in [0, 2]:
                properties = ET.SubElement(run, w + 'rPr')
                ET.SubElement(properties, w + ('b' if position == 0 else 'i'))
            ET.SubElement(run, w + 't').text = text
    baseline = ET.tostring(document)

    def package(xml):
        stream = io.BytesIO()
        with zipfile.ZipFile(stream, 'w') as archive:
            archive.writestr('word/document.xml', xml)
        stream.seek(0)
        return stream

    checks = {'source_shape_valid': verify_case2_source(package(baseline))['water_bearing_middle_runs'] == 1000}
    for fault in ['run_count', 'bold_style', 'italic_style', 'text_placement', 'paragraph_count']:
        changed = ET.fromstring(baseline)
        changed_body = changed.find(w + 'body')
        paragraph = changed_body[0]
        if fault == 'run_count':
            paragraph.remove(paragraph[-1])
        elif fault == 'bold_style':
            paragraph[0].find(w + 'rPr').find(w + 'b').set(w + 'val', '0')
        elif fault == 'italic_style':
            paragraph[2].find(w + 'rPr').find(w + 'i').set(w + 'val', 'false')
        elif fault == 'text_placement':
            left, right = paragraph[1].find(w + 't'), paragraph[2].find(w + 't')
            left.text, right.text = right.text, left.text
        else:
            changed_body.remove(changed_body[-1])
        try:
            verify_case2_source(package(ET.tostring(changed)))
            checks['source_shape_' + fault + '_refused'] = False
        except RuntimeError:
            checks['source_shape_' + fault + '_refused'] = True
    return checks


def plain_docx(path):
    with zipfile.ZipFile(path) as archive:
        xml = ET.fromstring(archive.read('word/document.xml'))
    ns = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    return [''.join(t.text or '' for t in p.iter(ns + 't'))
            for p in xml.find(ns + 'body') if p.tag == ns + 'p']


def execute(args):
    out = Path(args.output)
    out.mkdir(parents=False, exist_ok=False)
    report = {'status': 'incomplete', 'complete': False, 'samples': [], 'case1_correctness': [], 'trials': []}
    exit_code = 2
    namespaces = []
    try:
        proof_path = checked_file({'path': str(Path(args.proof).resolve()), 'sha256': args.proof_sha256})
        proof = json.loads(proof_path.read_text())
        report['proof_sha256'] = args.proof_sha256
        product, cli = authenticate(proof, report, True)
        os.environ['RDOCX_CLI'] = cli

        def sample(body, name, elapsed, cost):
            report['samples'].append({'body': body, 'setter': name, 'calls': 100, 'elapsed_seconds': elapsed, 'ms_per_call': cost})

        def correctness(body, cells):
            values = [[c.text, c.vertical_alignment == product.WD_CELL_VERTICAL_ALIGNMENT.CENTER, c.shading] for c in cells]
            require(len(values) == 100 and all(v == ['12.50', True, 'D9E2F3'] for v in values), 'Cell correctness failure')
            report['case1_correctness'].append({'body': body, 'values': values})

        def source(path):
            before = sha(path)
            report['case2_input_geometry'] = verify_case2_source(path)
            require(sha(path) == before, 'Source geometry check changed input')
            shutil.copyfile(path, out / 'case2-input.docx')
            report['input_sha256'] = before

        def trial(index, count, python_tuple, command_seconds, clocks, folder):
            record = {'trial': index, 'count': count, 'python_tuple_seconds': python_tuple,
                      'python_clock_readings': clocks, 'cli_seconds': command_seconds,
                      'cli_exit': 0, 'cli_exit_basis': 'Original subprocess.run(check=True) returned successfully'}
            for kind in ['py', 'cli']:
                destination = out / f'{kind}{index}.docx'
                shutil.copyfile(Path(folder) / destination.name, destination)
                record[kind + '_output_sha256'] = sha(destination)
            report['trials'].append(record)

        for number, original in [(args.case, ORIGINAL_CASE1 if args.case == 1 else ORIGINAL_CASE2)]:
            report[f'case{number}_pre_compiler_check'] = check_no_compilers()
            namespace = {'__name__': '__f283_original__', '_f283_sample': sample, '_f283_correctness': correctness,
                         '_f283_source': source, '_f283_trial': trial}
            namespaces.append(namespace)
            with (out / f'case{number}.stdout').open('x') as stdout:
                with contextlib.redirect_stdout(stdout):
                    exec(compile(transformed(original), f'<pinned-issue445-case{number}>', 'exec'), namespace)
            report[f'case{number}_gate_exit'] = namespace['_f283_gate_exit']
            report[f'case{number}_post_compiler_check'] = check_no_compilers()
        if args.case == 1:
            costs = namespaces[0]['costs']
            report['case1_thresholds'] = {name: {'costs_ms': cost, 'absolute_limit_strict_ms': 1.0,
                                              'relative_limit_inclusive_ms': 1.5 * cost[0] + .05,
                                              'pass': flat_score(cost[0], cost[2000])} for name, cost in costs.items()}
            require(len(report['samples']) == 9 and len(report['case1_correctness']) == 3, 'Missing cell samples')
            passed = all(v['pass'] for v in report['case1_thresholds'].values())
        else:
            report['case2_threshold'] = pair_score(namespaces[0]['python'], namespaces[0]['command'])
            require(len(report['trials']) == 3, 'Missing paired trials')
            require(all(t['count'] == 1000 and t['cli_exit'] == 0 for t in report['trials']), 'Missing replacement count or CLI failure')
            expected = [f'Section {i}: the plant treats ' + ('WATER' if i % 4 == 0 else 'air') + ' for the town, as the report explains.' for i in range(4000)]
            for index in range(3):
                for kind in ['py', 'cli']:
                    require(plain_docx(out / f'{kind}{index}.docx') == expected, 'Saved output text mismatch')
            require(sha(out / 'case2-input.docx') == report['input_sha256'], 'Source copy changed')
            passed = report['case2_threshold']['pass']
        authenticate(proof, {}, False)
        report['proof_unchanged'] = sha(proof_path) == args.proof_sha256
        require(report['proof_unchanged'], 'Proof changed during timing')
        require(passed == (report[f'case{args.case}_gate_exit'] == 0), 'Original/scorer disagreement')
        report.update({'complete': True, 'status': 'pass' if passed else 'threshold_failure'})
        exit_code = 0 if passed else 1
    except Exception as error:
        report['partial_original_state'] = [{key: namespace[key] for key in ['costs', 'python', 'command', 'trial', 'count', 't0', 't1', 't2', 't3'] if key in namespace} for namespace in namespaces]
        report['failure'] = {'type': type(error).__name__, 'message': str(error)}
        if isinstance(error, subprocess.CalledProcessError):
            report['failed_child'] = {'argv': error.cmd, 'exit': error.returncode}
            for label, value in [('stdout', error.stdout), ('stderr', error.stderr)]:
                if value is not None:
                    (out / ('failed-cli.' + label)).write_bytes(value if isinstance(value, bytes) else value.encode())
    finally:
        report['exit_code'] = exit_code
        atomic_json(out / 'report.json', report)
    return exit_code


def run_both(args):
    out = Path(args.output)
    out.mkdir(parents=False, exist_ok=False)
    summary = {'complete': False, 'status': 'incomplete', 'workers': []}
    exit_code = 2
    try:
        self_test()
        admit_host(host_facts())
        checked_file({'path': str(Path(args.proof).resolve()), 'sha256': args.proof_sha256})
        for number in [1, 2]:
            destination = out / f'case{number}'
            argv = [sys.executable, '-I', '-B', str(Path(__file__).resolve()), '--proof', args.proof,
                    '--proof-sha256', args.proof_sha256, '--output', str(destination), '--case', str(number)]
            with (out / f'worker{number}.stdout').open('x') as stdout, (out / f'worker{number}.stderr').open('x') as stderr:
                child = subprocess.run(argv, stdout=stdout, stderr=stderr, check=False)
            worker = {'argv': argv, 'child_exit': child.returncode}
            summary['workers'].append(worker)
            result = json.loads((destination / 'report.json').read_text())
            worker.update({'report_sha256': sha(destination / 'report.json'), 'result': result})
            require(child.returncode in [0, 1] and result['complete'] and result['exit_code'] == child.returncode, 'Incomplete or failed worker')
        passed = all(worker['child_exit'] == 0 for worker in summary['workers'])
        summary.update({'complete': True, 'status': 'pass' if passed else 'threshold_failure'})
        exit_code = 0 if passed else 1
    except Exception as error:
        summary['failure'] = {'type': type(error).__name__, 'message': str(error)}
    finally:
        summary['exit_code'] = exit_code
        atomic_json(out / 'report.json', summary)
    return exit_code


def prepare_dispatch(args):
    """Package an already Root-approved transfer into a local dispatch request.

    Validation-only preparation of existing approved data. It never contacts a
    service, approves a producer, starts a benchmark or imports the product.
    """
    output = Path(args.output)
    require(output.is_absolute(), 'Dispatch request output must be an absolute path')
    require(re.fullmatch('[0-9a-f]{64}', args.transfer_sha256),
            'Transfer SHA-256 must be lowercase hexadecimal')
    transfer_path = Path(args.transfer).resolve()
    require(transfer_path.is_absolute() and transfer_path.is_file(),
            'Missing absolute file: ' + str(transfer_path))
    transfer_raw = transfer_path.read_bytes()
    require(hashlib.sha256(transfer_raw).hexdigest() == args.transfer_sha256,
            'File identity mismatch: ' + str(transfer_path))
    transfer_text = transfer_raw.decode('utf-8')
    try:
        transfer = json.loads(transfer_text)
    except json.JSONDecodeError as error:
        raise RuntimeError('Transfer is not valid JSON: ' + str(error)) from None
    require(isinstance(transfer, dict) and transfer.get('schema') == 'f283-root-transfer-v1',
            'Unknown transfer schema')
    for key in ['producer_run_id', 'wheel_artifact_id', 'cli_artifact_id']:
        value = transfer.get(key)
        require(not isinstance(value, bool) and str(value).isdigit() and int(value) > 0,
                'Nonpositive or noninteger producer/artifact ID: ' + key)
    proof_text = transfer.get('proof_json')
    require(isinstance(proof_text, str), 'Missing transfer proof text')
    require(hashlib.sha256(proof_text.encode('utf-8')).hexdigest() == transfer.get('proof_sha256'),
            'Proof JSON differs from the transfer-pinned SHA-256')
    try:
        proof = json.loads(proof_text)
    except json.JSONDecodeError as error:
        raise RuntimeError('Proof is not valid JSON: ' + str(error)) from None
    require(isinstance(proof, dict) and proof.get('schema') == 'f283-root-approved-final-input-v1',
            'Unknown proof schema')
    source_sha = proof.get('source_commit')
    require(isinstance(source_sha, str) and re.fullmatch('[0-9a-f]{40}', source_sha),
            'Proof source_commit must be lowercase 40-hex')
    require(proof.get('build_mode_source_attestation_accepted') is True,
            'Build-mode/source attestation still pending Root review')
    receipts = proof.get('build_receipts')
    require(isinstance(receipts, dict), 'Missing proof build receipts')
    for key, record in [('source_inputs_json', proof.get('source_manifest')),
                        ('wheel_build_receipt_json', receipts.get('wheel')),
                        ('cli_build_receipt_json', receipts.get('cli'))]:
        require(isinstance(record, dict) and isinstance(record.get('sha256'), str),
                'Incomplete nested proof record: ' + key)
        payload = transfer.get(key)
        require(isinstance(payload, str), 'Missing transfer receipt text: ' + key)
        require(hashlib.sha256(payload.encode('utf-8')).hexdigest() == record['sha256'],
                'Receipt identity differs from nested proof: ' + key)
    require(args.source_ref.startswith('refs/heads/') and len(args.source_ref) > len('refs/heads/'),
            'Source ref must name a nonempty branch under refs/heads/')
    require(re.fullmatch('[0-9a-f]{40}', args.workflow_sha), 'Workflow SHA must be lowercase 40-hex')
    request = {'ref': args.source_ref[len('refs/heads/'):], 'inputs': {
        'owner_compatibility': False,
        'source_sha': source_sha,
        'source_ref': args.source_ref,
        'workflow_sha': args.workflow_sha,
        'runner_label': 'ubuntu-24.04',
        'config_sha': args.transfer_sha256,
        'f283_benchmark': True,
        'f283_approval_bundle': transfer_text}}
    request_bytes = (json.dumps(request, indent=2, allow_nan=False) + '\n').encode('ascii')
    require(len(request_bytes) <= 65535, 'Complete dispatch request exceeds 65535 bytes')
    atomic_bytes(output, request_bytes)
    print('Prepared dispatch request: ' + str(output) + ' (' + str(len(request_bytes))
          + ' bytes, sha256 ' + hashlib.sha256(request_bytes).hexdigest() + ')')
    return 0


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--self-test', action='store_true')
    parser.add_argument('--proof')
    parser.add_argument('--proof-sha256')
    parser.add_argument('--output')
    parser.add_argument('--case', type=int, choices=[1, 2], help=argparse.SUPPRESS)
    parser.add_argument('--prepare-dispatch', action='store_true')
    parser.add_argument('--transfer')
    parser.add_argument('--transfer-sha256')
    parser.add_argument('--source-ref')
    parser.add_argument('--workflow-sha')
    args = parser.parse_args()
    preparation = [args.prepare_dispatch, args.transfer, args.transfer_sha256, args.source_ref, args.workflow_sha]
    execution = [args.proof, args.proof_sha256, args.case]
    if args.self_test:
        require(not any(preparation + execution + [args.output]), 'Self-test does not accept execution or preparation options')
        print(json.dumps(self_test(), indent=2))
        return 0
    if any(preparation):
        require(not any(execution), 'Dispatch preparation does not accept execution options')
        require(all(preparation),
                'Dispatch preparation requires --transfer, --transfer-sha256, --source-ref, --workflow-sha and --output')
        return prepare_dispatch(args)
    require(all([args.proof, args.proof_sha256, args.output]), 'Explicit reviewed proof/hash and new output directory required')
    return execute(args) if args.case else run_both(args)


HOSTED_F285_437 = {
    1: b'"""Case 1: an edit costs time in proportion to styles.xml. The same one-table document is opened with its own\nstyles part (6 KB) and with 2000 unused paragraph styles added (419 KB). Each edit should cost about the same in\nboth. Builds its own input with rdocx and zipfile."""\nimport io, sys, time, zipfile\nimport rdocx\n\nLIMIT = 3.0  # allowed ratio between the large and the small styles part\n\n\ndef ms(fn, n):\n    t0 = time.perf_counter()\n    for i in range(n):\n        fn(i)\n    return 1000 * (time.perf_counter() - t0) / n\n\n\ndef with_styles(data, n):\n    zin, out = zipfile.ZipFile(io.BytesIO(data)), io.BytesIO()\n    extra = "".join(\n        f\'<w:style w:type="paragraph" w:customStyle="1" w:styleId="Extra{i}"><w:name w:val="Extra {i}"/>\'\n        f\'<w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="{i}"/></w:pPr>\'\n        f\'<w:rPr><w:sz w:val="{20 + i % 10}"/></w:rPr></w:style>\' for i in range(n)).encode()\n    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:\n        for item in zin.infolist():\n            x = zin.read(item.filename)\n            if item.filename == "word/styles.xml":\n                x = x.replace(b"</w:styles>", extra + b"</w:styles>")\n            z.writestr(item, x)\n    return out.getvalue()\n\n\ndef document(styles):\n    doc = rdocx.Document()\n    doc.add_paragraph("Intro text")\n    table = doc.add_table(3, 6)\n    for r in range(3):\n        for c in range(6):\n            table.cell(r, c).text = f"r{r}c{c}"\n    return rdocx.Document.from_bytes(with_styles(doc.to_bytes(), styles))\n\n\nOPS = {\n    "run.text = ...": lambda d, i: setattr(d.paragraphs[0].runs[0], "text", f"Intro {i}"),\n    "try_replace_text": lambda d, i: d.try_replace_text(f"r0c{i % 3}", f"r0c{i % 3}"),\n    "table.add_row()": lambda d, i: d.tables[0].add_row(),\n    "table.clone_row(1)": lambda d, i: d.tables[0].clone_row(1),\n    "cell paragraph alignment": lambda d, i: setattr(d.tables[0].cell(0, 5).paragraphs[0], "alignment", i % 2),\n}\nsizes = [len(zipfile.ZipFile(io.BytesIO(document(n).to_bytes())).read("word/styles.xml")) for n in (0, 2000)]\nprint(f"styles.xml: {sizes[0]} bytes, then {sizes[1]} bytes")\nfailed = False\nfor name, op in OPS.items():\n    small, large = (ms(lambda i: op(d, i), 10) for d in (document(0), document(2000)))\n    ratio = large / small\n    if ratio <= LIMIT:\n        print(f"PASS {name}: {small:.1f} ms, then {large:.1f} ms a call (x{ratio:.1f})")\n    else:\n        failed = True\n        print(f"FAIL {name} grows with styles.xml: got {small:.1f} ms, then {large:.1f} ms a call "\n              f"(x{ratio:.1f}), expected at most x{LIMIT:.0f}")\nsys.exit(1 if failed else 0)\n',
    2: b'"""Case 2: a setter reached through a table cell\'s paragraph or run costs time in proportion to the cell\'s place\nin the table and to the body around the table. The same setter on a body paragraph is constant. Builds its own\ninput with rdocx: a 40 x 6 table, then 2000 body paragraphs after it."""\nimport sys, time\nimport rdocx\nfrom rdocx.shared import Pt\n\nLIMIT = 3.0  # allowed ratio between the two sides of each check\n\n\ndef ms(fn, n=3):\n    t0 = time.perf_counter()\n    for i in range(n):\n        fn(i)\n    return 1000 * (time.perf_counter() - t0) / n\n\n\ndef document(body):\n    doc = rdocx.Document()\n    doc.add_paragraph("Intro text")\n    table = doc.add_table(40, 6)\n    for r in range(40):\n        for c in range(6):\n            table.cell(r, c).text = f"r{r}c{c}"\n    for i in range(body):\n        doc.add_paragraph(f"Body paragraph {i} with a few words.")\n    doc.add_style("TT", based_on="Normal", font_size=Pt(9))\n    return doc\n\n\nSETTERS = {\n    "paragraph.alignment": lambda p, i: setattr(p, "alignment", i % 2),\n    "paragraph.style": lambda p, i: setattr(p, "style", "TT" if i % 2 else "Normal"),\n    "runs[0].font.size": lambda p, i: setattr(p.runs[0].font, "size", Pt(9 + i % 2)),\n}\nfailed = False\n\n\ndef check(what, small, large):\n    global failed\n    ratio = large / small\n    if ratio <= LIMIT:\n        print(f"PASS {what}: {small:.1f} ms, then {large:.1f} ms (x{ratio:.1f})")\n    else:\n        failed = True\n        print(f"FAIL {what}: got {small:.1f} ms, then {large:.1f} ms (x{ratio:.1f}), expected at most x{LIMIT:.0f}")\n\n\ndoc = document(0)\nbody = ms(lambda i: setattr(doc.paragraphs[0], "alignment", i % 2), 20)\nprint(f"body paragraph alignment: {body:.2f} ms a call")\nfor name, setter in SETTERS.items():\n    first = ms(lambda i: setter(doc.tables[0].cell(0, 5).paragraphs[0], i))\n    last = ms(lambda i: setter(doc.tables[0].cell(39, 5).paragraphs[0], i))\n    check(f"{name} in cell (39, 5) against cell (0, 5)", first, last)\n# One untimed call on each document first, so both sides time warm calls.\nms(lambda i: setattr(doc.tables[0].cell(0, 5).paragraphs[0], "alignment", i % 2), 1)\nalone = ms(lambda i: setattr(doc.tables[0].cell(0, 5).paragraphs[0], "alignment", i % 2))\nbig = document(2000)\nms(lambda i: setattr(big.tables[0].cell(0, 5).paragraphs[0], "alignment", i % 2), 1)\naround = ms(lambda i: setattr(big.tables[0].cell(0, 5).paragraphs[0], "alignment", i % 2))\ncheck("paragraph.alignment in cell (0, 5) with 2000 body paragraphs against none", alone, around)\nsys.exit(1 if failed else 0)\n',
    3: b'"""Case 3: filling a table cell by cell costs time in the square of its cells. A paragraph style is set on every\ncell paragraph of a fresh table, one call per cell. The time per call should not depend on the table\'s size.\nBuilds its own input with rdocx."""\nimport sys, time\nimport rdocx\nfrom rdocx.shared import Pt\n\nLIMIT = 2.0  # allowed ratio of the time per call between the 120-cell and the 30-cell table\n\n\ndef per_call(rows):\n    doc = rdocx.Document()\n    doc.add_paragraph("Intro text")\n    doc.add_table(rows, 6)\n    doc.add_style("TT", based_on="Normal", font_size=Pt(9))\n    cells = [(r, c) for r in range(rows) for c in range(6)]\n    t0 = time.perf_counter()\n    for r, c in cells:\n        doc.tables[0].cell(r, c).paragraphs[0].style = "TT"\n    seconds = time.perf_counter() - t0\n    print(f"{len(cells):3} cells: {1000 * seconds / len(cells):5.1f} ms per call, {seconds:5.2f} s for the table")\n    return seconds / len(cells)\n\n\nsmall, large = per_call(5), per_call(20)\nratio = large / small\nif ratio <= LIMIT:\n    print(f"PASS time per call is flat: x{ratio:.1f} from 30 to 120 cells")\n    sys.exit(0)\nprint(f"FAIL time per call grows with the table: got x{ratio:.1f} from 30 to 120 cells, expected at most x{LIMIT:.0f}")\nsys.exit(1)\n',
}
HOSTED_F285_437_PINS = {1: '9b45590b4b91726fb879c4b828fec32277b292ae20b3606d1ebec065311d28bc', 2: '32a62408f14b3519a95990dc86194ffb6fb9b830658267dd358a3a8f319ebea8', 3: '2aff1c9c2db45933235e01372e6f094d849237882256cafdcecfad1843caae40'}

def hosted_437_instrument(original, case):
    if case == 3:
        old = b"    seconds = time.perf_counter() - t0\n"
        new = (b"    t1 = time.perf_counter()\n"
               b"    seconds = t1 - t0\n"
               b"    _f285_closed_sample(t0, t1, len(cells))\n")
    else:
        old = b"    return 1000 * (time.perf_counter() - t0) / n\n"
        new = (b"    t1 = time.perf_counter()\n"
               b"    _f285_closed_sample(t0, t1, n)\n"
               b"    return 1000 * (t1 - t0) / n\n")
    require(original.count(old) == 1 and new not in original, "Original clock anchor differs")
    derived = original.replace(old, new, 1)
    require(derived.count(new) == 1 and derived.replace(new, old, 1) == original,
            "Clock instruction recording is not lexically reversible")
    if case == 1:
        before = b"    return out.getvalue()\n"
        after = b"    return _f285_capture_fixture(out.getvalue(), n)\n"
        require(derived.count(before) == 1, "Original generated fixture byte seat differs")
        derived = derived.replace(before, after, 1)
        require(derived.replace(after, before, 1).replace(new, old, 1) == original,
                "Fixture observation and clock transform are not exactly reversible")
    return derived


def hosted_437_sample_labels(case):
    if case == 1:
        operations = ("run.text = ...", "try_replace_text", "table.add_row()",
                      "table.clone_row(1)", "cell paragraph alignment")
        return [(f"{operation}, styles={styles}", 10, "scored")
                for operation in operations for styles in (0, 2000)]
    if case == 2:
        operations = ("paragraph.alignment", "paragraph.style", "runs[0].font.size")
        return [("body paragraph alignment", 20, "original diagnostic"), *[
            (f"{operation}, cell ({row}, 5)", 3, "scored cold")
            for operation in operations for row in (0, 39)], *[
            (f"body-place body={body}, {kind}", count, role)
            for body in (0, 2000) for kind, count, role in (
                ("warmup", 1, "original discarded warmup"), ("timed", 3, "scored warm"))]]
    return [("fresh table, 30 cells", 30, "scored"), ("fresh table, 120 cells", 120, "scored")]


def hosted_437_scored(case, samples, namespace):
    values = [row["ms_per_call"] for row in samples]
    if case == 1:
        require(namespace["sizes"] == [6466, 419136], "Original style sizes differ")
        return {samples[index]["label"].split(", styles=")[0]: values[index+1] / values[index] <= 3.0
                for index in range(0, 10, 2)}
    if case == 2:
        result = {samples[index]["label"].split(", cell")[0]: values[index+1] / values[index] <= 3.0
                  for index in (1, 3, 5)}
        result["warm body placement alignment"] = values[10] / values[8] <= 3.0
        return result
    seconds_per_cell = [(row["end_seconds"] - row["start_seconds"]) / row["original_iterations"]
                        for row in samples]
    return {"per-cell fill": seconds_per_cell[1] / seconds_per_cell[0] <= 2.0}


def hosted_execute_445(args):
    out = Path(args.output)
    out.mkdir(parents=False, exist_ok=False)
    report = {'status': 'incomplete', 'complete': False, 'samples': [], 'case1_correctness': [], 'trials': [], 'partial_artifacts': [], 'partial_capture_errors': []}
    exit_code = 2
    namespaces = []
    try:
        proof_path = checked_file({'path': str(Path(args.proof).resolve()), 'sha256': args.proof_sha256})
        proof = json.loads(proof_path.read_text())
        report['proof_sha256'] = args.proof_sha256
        initial_identity = {}
        product, cli = hosted_admit(proof, initial_identity, True)
        report['before_identity'] = initial_identity
        os.environ['RDOCX_CLI'] = cli

        def sample(body, name, elapsed, cost):
            report['samples'].append({'body': body, 'setter': name, 'calls': 100, 'elapsed_seconds': elapsed, 'ms_per_call': cost})

        def correctness(body, cells):
            values = [[c.text, c.vertical_alignment == product.WD_CELL_VERTICAL_ALIGNMENT.CENTER, c.shading] for c in cells]
            require(len(values) == 100 and all(v == ['12.50', True, 'D9E2F3'] for v in values), 'Cell correctness failure')
            report['case1_correctness'].append({'body': body, 'values': values})

        def source(path):
            before = sha(path)
            report['case2_input_geometry'] = verify_case2_source(path)
            require(sha(path) == before, 'Source geometry check changed input')
            shutil.copyfile(path, out / 'case2-input.docx')
            report['input_sha256'] = before

        def trial(index, count, python_tuple, command_seconds, clocks, folder):
            record = {'trial': index, 'count': count, 'python_tuple_seconds': python_tuple,
                      'python_clock_readings': clocks, 'cli_seconds': command_seconds,
                      'cli_exit': 0, 'cli_exit_basis': 'Original subprocess.run(check=True) returned successfully'}
            for kind in ['py', 'cli']:
                destination = out / f'{kind}{index}.docx'
                shutil.copyfile(Path(folder) / destination.name, destination)
                record[kind + '_output_sha256'] = sha(destination)
            report['trials'].append(record)

        def partial(folder):
            for name in ('in.docx','py0.docx','py1.docx','py2.docx','cli0.docx','cli1.docx','cli2.docx'):
                origin=Path(folder)/name
                if origin.is_file():
                    destination=out/('partial-'+name)
                    shutil.copyfile(origin,destination)
                    original_pin=hosted_file(origin);copied=hosted_file(destination)
                    require((original_pin['sha256'],original_pin['bytes'])==(copied['sha256'],copied['bytes']),'Partial original output copy differs')
                    report['partial_artifacts'].append({'original':original_pin,'retained':copied,'qualified':False})

        def partial_failure(error):
            report['partial_capture_errors'].append({'type':type(error).__name__,'message':str(error)})

        for number, original in [(args.case, ORIGINAL_CASE1 if args.case == 1 else ORIGINAL_CASE2)]:
            report[f'case{number}_pre_compiler_check'] = check_no_compilers()
            namespace = {'__name__': '__f283_original__', '_f283_sample': sample, '_f283_correctness': correctness,
                         '_f283_source': source, '_f283_trial': trial, '_f285_capture_partial': partial, '_f285_capture_failure': partial_failure}
            namespaces.append(namespace)
            with (out / f'case{number}.stdout').open('x') as stdout:
                with contextlib.redirect_stdout(stdout):
                    executed = ast.unparse(hosted_transformed(original)) + '\n'
                    (out / 'ORIGINAL.py').write_text(original)
                    (out / 'INSTRUMENTED.py').write_text(executed)
                    exec(compile(executed, str(out / 'INSTRUMENTED.py'), 'exec'), namespace)
            report[f'case{number}_gate_exit'] = namespace['_f283_gate_exit']
            report[f'case{number}_post_compiler_check'] = check_no_compilers()
        if args.case == 1:
            costs = namespaces[0]['costs']
            report['case1_thresholds'] = {name: {'costs_ms': cost, 'absolute_limit_strict_ms': 1.0,
                                              'relative_limit_inclusive_ms': 1.5 * cost[0] + .05,
                                              'pass': flat_score(cost[0], cost[2000])} for name, cost in costs.items()}
            require(len(report['samples']) == 9 and len(report['case1_correctness']) == 3, 'Missing cell samples')
            passed = all(v['pass'] for v in report['case1_thresholds'].values())
        else:
            report['case2_threshold'] = pair_score(namespaces[0]['python'], namespaces[0]['command'])
            require(len(report['trials']) == 3, 'Missing paired trials')
            require(all(t['count'] == 1000 and t['cli_exit'] == 0 for t in report['trials']), 'Missing replacement count or CLI failure')
            expected = [f'Section {i}: the plant treats ' + ('WATER' if i % 4 == 0 else 'air') + ' for the town, as the report explains.' for i in range(4000)]
            for index in range(3):
                for kind in ['py', 'cli']:
                    require(plain_docx(out / f'{kind}{index}.docx') == expected, 'Saved output text mismatch')
            require(sha(out / 'case2-input.docx') == report['input_sha256'], 'Source copy changed')
            passed = report['case2_threshold']['pass']
        final_identity = {}
        hosted_admit(proof, final_identity, False)
        report['after_identity'] = final_identity
        require(final_identity == initial_identity, 'Hosted installed/source identity changed across original445')
        report['proof_unchanged'] = sha(proof_path) == args.proof_sha256
        require(report['proof_unchanged'], 'Proof changed during timing')
        require(passed == (report[f'case{args.case}_gate_exit'] == 0), 'Original/scorer disagreement')
        report.update({'complete': True, 'status': 'pass' if passed else 'threshold_failure'})
        exit_code = 0 if passed else 1
    except Exception as error:
        report['partial_original_state'] = [{key: namespace[key] for key in ['costs', 'python', 'command', 'trial', 'count', 't0', 't1', 't2', 't3'] if key in namespace} for namespace in namespaces]
        report['failure'] = {'type': type(error).__name__, 'message': str(error)}
        if isinstance(error, subprocess.CalledProcessError):
            report['failed_child'] = {'argv': error.cmd, 'exit': error.returncode}
            for label, value in [('stdout', error.stdout), ('stderr', error.stderr)]:
                if value is not None:
                    (out / ('failed-cli.' + label)).write_bytes(value if isinstance(value, bytes) else value.encode())
    finally:
        report['exit_code'] = exit_code
        atomic_json(out / 'report.json', report)
    return exit_code


# Separate hosted F285 route. The strict independently approved F283 route above
# remains unchanged and never consumes this observed same-job admission schema.
HOSTED_F285_CARGO_SHIM = '"""Build-only byte-forwarding Cargo witness. Never a product or timing shim."""\nimport hashlib\nimport json\nimport os\nfrom pathlib import Path\nimport selectors\nimport signal\nimport subprocess\nimport sys\nimport time\n\nPREFIX = \'F285_CAPTURE_\'\nLIMIT = 64 * 1024 * 1024\n\n\ndef put(path, value):\n    with path.open(\'x\') as stream:\n        json.dump(value, stream, indent=2, allow_nan=False)\n        stream.write(\'\\n\'); stream.flush(); os.fsync(stream.fileno())\n\n\ndef send(fd, payload):\n    view = memoryview(payload)\n    while view:\n        written = os.write(fd, view)\n        if written <= 0:\n            raise OSError(\'Cargo forwarding made no progress\')\n        view = view[written:]\n\n\ndef main():\n    root = Path(os.environ[PREFIX + \'ROOT\'])\n    cargo = os.environ[PREFIX + \'REAL_CARGO\']\n    original_path = os.environ[PREFIX + \'ORIGINAL_PATH\']\n    original_cargo = json.loads(os.environ[PREFIX + \'ORIGINAL_CARGO\'])\n    assert Path(cargo).is_absolute() and Path(cargo).resolve(strict=True) == Path(cargo)\n    assert root.is_absolute() and root.resolve(strict=True) == root\n    environment = {k: v for k, v in os.environ.items() if not k.startswith(PREFIX)}\n    environment[\'PATH\'] = original_path\n    if original_cargo is None:\n        environment.pop(\'CARGO\', None)\n    else:\n        environment[\'CARGO\'] = original_cargo\n    folder = root / str(os.getpid())\n    folder.mkdir(mode=0o700)\n    argv = [cargo, *sys.argv[1:]]\n    record = {\'argv\': argv, \'environment\': environment, \'cwd\': os.getcwd(),\n              \'pid\': None, \'actual_exit\': None, \'capture_complete\': False,\n              \'streams\': {}, \'capture_errors\': [], \'stderr\': \'inherited unchanged and retained by outer Maturin owned stderr\'}\n    put(folder / \'REQUEST.json\', {\'argv\': argv, \'environment\': environment, \'cwd\': os.getcwd()})\n    request_bytes=(folder/\'REQUEST.json\').read_bytes()\n    request_pin={\'path\':str(folder/\'REQUEST.json\'),\'bytes\':len(request_bytes),\'sha256\':hashlib.sha256(request_bytes).hexdigest()}\n    record[\'request\']=request_pin\n    record[\'shim_pid\']=os.getpid()\n    record[\'cargo_executable\']={\'path\':cargo,\'bytes\':Path(cargo).stat().st_size,\'sha256\':hashlib.sha256(Path(cargo).read_bytes()).hexdigest()}\n    child = None\n    returncode = None\n    streams = {}\n    try:\n        # stdin is inherited unchanged. Cargo stdout remains a pipe, as in the\n        # confirmed Maturin compile route. Both output byte streams are forwarded.\n        record[\'prelaunch_monotonic_ns\']=time.monotonic_ns()\n        child = subprocess.Popen(argv, env=environment, stdin=None,\n                                 stdout=subprocess.PIPE, stderr=None)\n        record[\'pid\'] = child.pid\n        record[\'launch_monotonic_ns\']=time.monotonic_ns()\n        physical=None\n        try:\n            stat_text=Path(\'/proc\')/str(child.pid)/\'stat\'\n            proc=stat_text.read_text(); tail=proc[proc.rindex(\')\')+2:].split()\n            physical={\'pid\':child.pid,\'parent\':int(tail[1]),\'pgid\':int(tail[2]),\'start\':int(tail[19]),\'name\':proc[proc.index(\'(\')+1:proc.rindex(\')\')]}\n        except (FileNotFoundError,ProcessLookupError):\n            pass\n        put(folder / \'START.json\', {\'pid\': child.pid, \'shim_pid\': os.getpid(),\'request\':request_pin,\n            \'prelaunch_monotonic_ns\':record[\'prelaunch_monotonic_ns\'],\'launch_monotonic_ns\':record[\'launch_monotonic_ns\'],\n            \'physical_process\':physical,\'cargo_executable\':record[\'cargo_executable\']})\n        selector = selectors.DefaultSelector()\n        for name, source, destination in [(\'stdout\', child.stdout, 1)]:\n            held = (folder / name).open(\'xb\')\n            streams[name] = {\'file\': held, \'source\': source, \'destination\': destination,\n                             \'total\': 0, \'retained\': 0, \'sha256\': hashlib.sha256()}\n            selector.register(source, selectors.EVENT_READ, name)\n        while selector.get_map():\n            for key, _ in selector.select():\n                name = key.data\n                item = streams[name]\n                payload = os.read(key.fd, 65536)\n                if not payload:\n                    selector.unregister(key.fileobj)\n                    continue\n                item[\'total\'] += len(payload)\n                item[\'sha256\'].update(payload)\n                available = max(0, LIMIT - item[\'retained\'])\n                if available:\n                    try:\n                        saved = payload[:available]\n                        item[\'file\'].write(saved)\n                        item[\'retained\'] += len(saved)\n                    except BaseException as error:\n                        record[\'capture_errors\'].append({\'stream\': name, \'type\': type(error).__name__, \'message\': str(error)})\n                # No diagnostic or framing bytes enter either original channel.\n                send(item[\'destination\'], payload)\n        returncode = child.wait()\n    except BaseException as error:\n        record[\'capture_errors\'].append({\'type\': type(error).__name__, \'message\': str(error)})\n        if child is not None:\n            try:\n                child.kill()\n            except ProcessLookupError:\n                pass\n            returncode = child.wait()\n    finally:\n        for name, item in streams.items():\n            try:\n                item[\'file\'].flush(); os.fsync(item[\'file\'].fileno()); item[\'file\'].close()\n                item[\'source\'].close()\n            except BaseException as error:\n                record[\'capture_errors\'].append({\'stream\': name, \'type\': type(error).__name__, \'message\': str(error)})\n            record[\'streams\'][name] = {\'path\': str(folder / name), \'total_bytes\': item[\'total\'],\n                \'retained_bytes\': item[\'retained\'], \'full_sha256\': item[\'sha256\'].hexdigest(),\n                \'limit_bytes\': LIMIT}\n        record[\'actual_exit\'] = returncode\n        record[\'exit_monotonic_ns\']=time.monotonic_ns()\n        record[\'capture_complete\'] = (returncode is not None and not record[\'capture_errors\']\n            and set(record[\'streams\']) == {\'stdout\'}\n            and all(v[\'total_bytes\'] == v[\'retained_bytes\'] for v in record[\'streams\'].values()))\n        put(folder / \'RESULT.json\', record)\n    if returncode is None:\n        return 125\n    if returncode < 0:\n        signum = -returncode\n        signal.signal(signum, signal.SIG_DFL)\n        os.kill(os.getpid(), signum)\n        return 128 + signum\n    return returncode\n\n\nif __name__ == \'__main__\':\n    raise SystemExit(main())\n'

HOSTED_F285_ORDER = ('437-1', '437-2', '437-3', '445-1', '445-2')
HOSTED_F285_NAMES = {'cargo', 'rustc', 'cc', 'clang', 'clang++', 'gcc', 'g++',
                    'maturin', 'ninja', 'pip', 'uv'}
HOSTED_F285_LIVE_STATES_EXCLUDED = {'Z', 'X', 'x'}
HOSTED_F285_MAX_CADENCE_LATENESS = 0.1
HOSTED_F285_FORBIDDEN_NATIVE_EXPORTS = (
    '_staging_work', '_reopen_work', '_word_whole_body_work', '_word_piece_work',
    '_word_piece_alignments', '_word_transaction_work', '_word_transaction_outputs',
    '_word_splice_work', '_scoped_normalization_work', '_memory_policy_install',
    '_memory_policy_endpoints',
)


def hosted_file(path):
    path = Path(path)
    require(path.is_absolute() and path.resolve(strict=True) == path and path.is_file(), 'Exact hosted physical file required')
    data = path.read_bytes()
    return {'path': str(path), 'bytes': len(data), 'sha256': hashlib.sha256(data).hexdigest()}


def hosted_identity(pid):
    text=(Path('/proc')/str(pid)/'stat').read_text(); tail=text[text.rindex(')')+2:].split()
    return {'pid':int(pid),'parent':int(tail[1]),'pgid':int(tail[2]),'start':int(tail[19]),'state':tail[0]}

def hosted_group_witness(pgid):
    import time
    value={'pgid':pgid,'begin_monotonic_ns':time.monotonic_ns(),'drained':False,'members':[],'errors':[]}
    try:
        table=hosted_proc_table()
        value['members']=[row for row in table['processes'].values() if row['pgid']==pgid]
        value['missed']=table['missed']
        require(not any(x['error']=='PermissionError' for x in table['missed']),'Process group observation inaccessible')
        value['drained']=not any(row['state']!='Z' for row in value['members'])
    except BaseException as error:value['errors'].append({'type':type(error).__name__,'message':str(error)})
    value['end_monotonic_ns']=time.monotonic_ns()
    return value

def hosted_owned_role(table,pid,owners,identities):
    row=table.get(str(pid))
    if row is None:return False
    if pid in owners:
        expected=identities[str(pid)]
        require(all(row[k]==expected[k] for k in ('pid','pgid','start')),'Required owner identity changed')
        return True
    if row['pgid']!=identities[str(owners[0])]['pgid']:return False
    visited=set(); current=row
    while current['pid'] not in visited:
        visited.add(current['pid'])
        if current['parent']==owners[0]:
            root=table.get(str(owners[0]))
            return root is not None and all(root[k]==identities[str(owners[0])][k] for k in ('pid','pgid','start'))
        current=table.get(str(current['parent']))
        if current is None:return False
    return False

def hosted_sampled_names(*rows):
    evidence=[]
    for index,row in enumerate(rows):
        for bracket in ('thread_before','thread_after'):
            for process in row.get(bracket,{}).get('processes',{}).values():
                if (process['name'] in HOSTED_F285_NAMES
                        and process['state'] not in HOSTED_F285_LIVE_STATES_EXCLUDED):
                    evidence.append({'snapshot':index,'bracket':bracket,'process':process})
    return evidence

def hosted_monitor_join(folder,monitor,receipt,worker_record):
    start=hosted_read(hosted_file(folder/'START.json'));result=hosted_read(hosted_file(folder/'RESULT.json'))
    require(type(monitor.pid) is int and monitor.pid>0 and type(monitor.exitcode) is int and monitor.exitcode==0
        and start['pid']==start['pgid']==result['pid']==result['pgid']==monitor.pid and result['identity']==start['identity']
        and result['request']==start['request']==hosted_file(folder/'REQUEST.json') and result['failure'] is None and type(result['exit']) is int and result['exit']==monitor.exitcode
        and result['START.json']==hosted_file(folder/'START.json'),
        'Actual monitor start/result identity mismatch')
    require(receipt['ack_file']==hosted_file(folder/'ACK.json') and hosted_read(receipt['ack_file'])==receipt['ack'],'Physical monitor ack differs from pipe')
    ack=receipt['ack'];terminal=hosted_read(ack['terminal']);last=hosted_read(terminal['intervals'][-1]);initial=hosted_read(terminal['ready']['initial'])
    require(ack['pid']==monitor.pid and ack['terminal']==hosted_file(folder/'MONITOR.json') and result['MONITOR.json']==ack['terminal']
        and result['ACK.json']==receipt['ack_file'] and terminal['complete'] is ack['complete'] is True
        and terminal['passed']==ack['passed'] and terminal['flush_acknowledged'] is True and terminal['failure'] is None
        and last['final'] is True,'Actual final monitor terminal/ack mismatch')
    for name in ('stdout','stderr'):require(result['streams'][name]==hosted_file(folder/name),'Monitor physical stream changed')
    require(initial['cpu_end']<=worker_record['prelaunch_monotonic_ns']/1e9<=worker_record['launch_return_monotonic_ns']/1e9
        <=worker_record['exit_observed_monotonic_ns']/1e9<=worker_record['drain_witness']['end_monotonic_ns']/1e9
        <=worker_record['finish_sent_monotonic_ns']/1e9<=terminal['finish_received_monotonic_ns']/1e9
        <=last['aggregate_after']['cpu_begin']<=terminal['flush_completed_monotonic_ns']/1e9
        <=ack['ack_monotonic_ns']/1e9<=worker_record['ack_received_monotonic_ns']/1e9,'Actual launch/exit/drain/final flush timeline mismatch')
    require(terminal['ready']==worker_record['monitor_start'],'Monitor initial receipt differs from parent registration')
    owners=terminal['owner_identities'];require(all(owners[str(worker_record['pid'])][k]==worker_record['identity'][k] for k in ('pid','parent','pgid','start')),'Worker kernel identity differs from monitor')
    return {'pid':monitor.pid,'exit':monitor.exitcode,'terminal':ack['terminal'],'ack':receipt['ack_file'],
            'passed':ack['passed'],'complete':ack['complete'],'process_result':hosted_file(folder/'RESULT.json'),
            'drain_witness':hosted_group_witness(monitor.pid)}

class HostedInstrument(Instrument):
    def visit_With(self,node):
        self.generic_visit(node)
        selected=any(isinstance(item.context_expr,ast.Call) and ast.unparse(item.context_expr.func)=='tempfile.TemporaryDirectory'
            and isinstance(item.optional_vars,ast.Name) and item.optional_vars.id=='folder' for item in node.items)
        if selected:
            handler=ast.parse('try:\n pass\nexcept BaseException as _f285_original_error:\n try:\n  _f285_capture_partial(folder)\n except BaseException as _f285_capture_error:\n  try:\n   _f285_capture_failure(_f285_capture_error)\n  except BaseException:\n   pass\n raise\n').body[0]
            handler.body=node.body;node.body=[handler]
        return node

class HostedStrip(Strip):
    def visit_Try(self,node):
        if len(node.handlers)==1 and node.handlers[0].name=='_f285_original_error':
            return self.visit(ast.Module(body=node.body,type_ignores=[])).body
        return self.generic_visit(node)

def hosted_transformed(source):
    original=ast.parse(source);instrumented=ast.fix_missing_locations(HostedInstrument().visit(ast.parse(source)))
    stripped=ast.fix_missing_locations(HostedStrip().visit(ast.parse(ast.unparse(instrumented))))
    require(ast.dump(original)==ast.dump(stripped),'Hosted exception observer changed original workload AST')
    return instrumented

def hosted_read(pin):
    import stat
    path=Path(pin['path'])
    require(path.is_absolute() and path.resolve(strict=True)==path,'Exact physical JSON receipt required')
    with path.open('rb') as held:
        before=os.fstat(held.fileno()); payload=held.read(); after=os.fstat(held.fileno()); named=path.stat()
    identity=lambda s:(s.st_dev,s.st_ino,s.st_mode,s.st_size,s.st_mtime_ns,s.st_ctime_ns)
    require(stat.S_ISREG(before.st_mode) and identity(before)==identity(after)==identity(named)
            and len(payload)==pin['bytes'] and hashlib.sha256(payload).hexdigest()==pin['sha256'],'Held JSON receipt changed')
    return json.loads(payload)


def hosted_source(recipe):
    import stat
    root = Path(recipe['source_root'])
    env = {'HOME': str(Path.home()), 'PATH': '/usr/bin:/bin', 'GIT_NO_REPLACE_OBJECTS': '1'}
    def git(*args):
        return subprocess.check_output(['/usr/bin/git', '-C', str(root), *args], env=env)
    require(git('rev-parse', 'HEAD', 'HEAD^{tree}').decode().splitlines() ==
            [recipe['source_commit'], recipe['source_tree']] and not git('status', '--porcelain=v1', '-z'),
            'Hosted source must be the exact clean reviewed commit/tree')
    rows = {}
    for record in git('ls-tree', '-r', '-z', '--full-tree', recipe['source_commit']).split(b'\0'):
        if not record:
            continue
        spec, name = record.split(b'\t', 1)
        mode, kind, blob = spec.decode().split()
        relative = os.fsdecode(name)
        require(kind == 'blob' and mode in ('100644', '100755') and not Path(relative).is_absolute()
                and '..' not in Path(relative).parts and relative not in rows, 'Exact tracked hosted file required')
        path = root / relative
        require(not path.is_symlink() and stat.S_ISREG(path.lstat().st_mode), 'Regular tracked hosted file required')
        data = path.read_bytes()
        require(hashlib.sha1(f'blob {len(data)}\0'.encode() + data).hexdigest() == blob
                and ('100755' if path.lstat().st_mode & stat.S_IXUSR else '100644') == mode,
                'Hosted source blob or mode changed')
        rows[relative] = {'git_mode': mode, 'git_blob': blob, 'sha256': hashlib.sha256(data).hexdigest()}
    require(rows and 'Cargo.lock' in rows and 'scripts/benchmark_f283.py' in rows, 'Incomplete hosted source manifest')
    return {'commit': recipe['source_commit'], 'tree': recipe['source_tree'], 'files': rows}


def hosted_proc_snapshot(owners=()):
    import time
    result = {'errors': [], 'raw': {}, 'monotonic_begin': time.monotonic()}
    try:
        result['cpu_begin'] = time.monotonic()
        text = Path('/proc/stat').read_text().splitlines()[0]
        result['cpu_end'] = time.monotonic(); result['raw']['cpu'] = text
        fields = text.split(); require(fields[0] == 'cpu' and len(fields) >= 11, 'Full guest CPU accounting unavailable')
        result['cpu'] = [int(v) for v in fields[1:]]
        result['ticks_per_second'] = os.sysconf('SC_CLK_TCK')
        result['busy'] = sum(result['cpu'][k] for k in (0, 1, 2, 5, 6, 7))
        result['thread_before'] = hosted_proc_table(owners)
        result['runnable_begin'] = time.monotonic()
        load = Path('/proc/loadavg').read_text(); result['raw']['loadavg'] = load
        result['runnable_end'] = time.monotonic(); result['runnable'] = int(load.split()[3].split('/')[0])
        result['thread_after'] = hosted_proc_table(owners)
        result['processes'] = result['thread_after']['processes']
        pressure = Path('/proc/pressure/cpu').read_text(); result['raw']['pressure'] = pressure
        some = next(x for x in pressure.splitlines() if x.startswith('some '))
        result['pressure_some_avg10'] = float(dict(x.split('=') for x in some.split()[1:])['avg10'])
    except BaseException as error:
        result['errors'].append({'type': type(error).__name__, 'message': str(error)})
    result['monotonic_end'] = time.monotonic()
    return result


def hosted_quiet(output,label,deadline):
    import time
    folder=Path(output)/label;folder.mkdir();record={'complete':False,'passed':False,'samples':[],'failure':None}
    try:
        before=hosted_proc_snapshot();atomic_json(folder/'INITIAL.json',before);hosted_snapshot_valid(before)
        anchor=before['cpu_end'];initial_names=hosted_sampled_names(before)
        require(not initial_names,'Prohibited live name sampled at quiet start')
        for index in range(30):
            scheduled=anchor+index+1
            require(scheduled<deadline-120,'Controller cleanup reserve reached')
            time.sleep(max(0,scheduled-time.monotonic()));begin=time.monotonic()
            after=hosted_proc_snapshot();names=hosted_sampled_names(before,after)
            sample={'before':before,'after':after,'scheduled':scheduled,'acquisition_begin':begin,
                'lateness':begin-scheduled,'aggregate_lateness':after.get('cpu_end', begin)-scheduled,
                'sampled_names':names,'passed':False}
            try:
                hosted_regular_cadence(scheduled,begin,after)
                delta=hosted_deltas(before,after);total=sum(delta[:8]);require(total>0,'No observed quiet CPU ticks')
                sample.update({'raw_deltas':delta,'idle_fraction':delta[3]/total,
                    'passed':delta[3]/total>=.95 and after['runnable']<=1 and after['pressure_some_avg10']<=1.0 and not names})
            finally:
                atomic_json(folder/f'{index:02d}.json',sample);record['samples'].append(hosted_file(folder/f'{index:02d}.json'))
            before=after
        record.update({'complete':True,'passed':all(hosted_read(x)['passed'] for x in record['samples'])})
    except BaseException as error:record['failure']={'type':type(error).__name__,'message':str(error)}
    finally:atomic_json(folder/'END.json',record)
    return record


def hosted_regular_cadence(scheduled,begin,aggregate):
    require(scheduled <= begin <= aggregate.get('cpu_begin', float('inf'))
            <= aggregate.get('cpu_end', float('inf')) <= scheduled + HOSTED_F285_MAX_CADENCE_LATENESS,
            'Missed absolute one-second aggregate boundary')


def hosted_monitor(connection,report_path,controller_pid):
    import time
    report={'intervals':[],'failure':None,'complete':False,'flush_acknowledged':False,
            'scope':'sampled names and guest accounting ticks; no complete process or true CPU bound'}
    try:
        before=hosted_proc_snapshot();atomic_json(Path(str(report_path)+'.initial.json'),before);hosted_snapshot_valid(before)
        ready={'ready':True,'pid':os.getpid(),'initial':hosted_file(Path(str(report_path)+'.initial.json')),
               'ready_monotonic_ns':time.monotonic_ns()};connection.send(ready)
        command=connection.recv();require(command[0]=='worker' and type(command[1]) is int and command[1]>0,'Exact worker registration required')
        worker=command[1];owners=(worker,controller_pid,os.getpid());table=hosted_proc_table(owners)['processes']
        identities={str(pid):table[str(pid)] for pid in owners}
        require(identities[str(worker)]['parent']==controller_pid and identities[str(worker)]['pgid']==worker
            and identities[str(os.getpid())]['parent']==controller_pid and identities[str(os.getpid())]['pgid']==os.getpid(),'Actual owner lineage/group mismatch')
        report['owner_identities']=identities;report['ready']=ready;report['registration_monotonic_ns']=time.monotonic_ns()
        owned_before=hosted_proc_snapshot(owners);finished=False;sequence=0;anchor=before['cpu_end'];finish_received=None
        while not finished:
            scheduled=anchor+sequence+1
            if finish_received is None and connection.poll(max(0,scheduled-time.monotonic())):
                require(connection.recv()==['finish'],'Exact final flush request required')
                finish_received=time.monotonic_ns();report['finish_received_monotonic_ns']=finish_received
            begin=time.monotonic()
            finished=finish_received is not None and finish_received/1e9 < scheduled and begin < scheduled
            owned_after=hosted_proc_snapshot(owners);after=hosted_proc_snapshot(owners)
            names=hosted_sampled_names(before,owned_before,owned_after,after)
            interval={'aggregate_before':before,'owned_before':owned_before,'owned_after':owned_after,'aggregate_after':after,
                      'scheduled':scheduled,'acquisition_begin':begin,'aggregate_lateness':after.get('cpu_end',begin)-scheduled,
                      'sampled_names':names,'final':finished,'passed':False}
            try:
                if finished:
                    require(after["cpu_end"] < scheduled,
                            "Final aggregate crossed an unobserved scheduled boundary")
                else:
                    hosted_regular_cadence(scheduled,begin,after)
                delta=hosted_deltas(before,after);hosted_snapshot_valid(owned_before);hosted_snapshot_valid(owned_after)
                require(before['cpu_end']<=owned_before['monotonic_begin']<=owned_after['monotonic_end']<=after['cpu_begin'],'Owned credit interval outside aggregate bracket')
                require(all(str(pid) in owned_before['processes'] and str(pid) in owned_after['processes'] for pid in owners),'Expected owner absent from credit interval')
                credit=0;credited=[]
                for pid,left in owned_before['processes'].items():
                    right=owned_after['processes'].get(pid)
                    if right is None:continue
                    require(all(left[k]==right[k] for k in ('pid','pgid','start')),'Observed PID identity replaced')
                    if not (hosted_owned_role(owned_before['processes'],int(pid),owners,identities)
                            and hosted_owned_role(owned_after['processes'],int(pid),owners,identities)):continue
                    a={x['tid']:x for x in left['threads']};b={x['tid']:x for x in right['threads']}
                    for tid,one in a.items():
                        two=b.get(tid)
                        if two is None:continue
                        require(one['start']==two['start'],'Observed CPU thread identity replaced')
                        changes=[two[k]-one[k] for k in ('utime','stime')];require(all(x>=0 for x in changes),'Owned thread CPU counter regressed')
                        credit+=sum(changes);credited.append({'process':int(pid),'before':one,'after':two,'ticks':sum(changes)})
                residual=sum(delta[k] for k in (0,1,2,5,6,7))-credit;require(residual>=0,'Negative observed residual, no clamp')
                duration=after['cpu_begin']-before['cpu_end'];require(duration>0,'Unprovable interval duration')
                runnable=hosted_runnable(after,owners,identities)
                interval.update({'raw_deltas':delta,'credited_thread_evidence':credited,'owned_credit_ticks':credit,'residual_ticks':residual,
                    'duration':duration,'runnable_evidence':runnable,
                    'passed':residual/after['ticks_per_second']<=.05*duration and after['pressure_some_avg10']<=5.0
                             and after['runnable']<=runnable['observed_runnable_threads'] and not names})
            finally:
                part=Path(str(report_path)+f'.{len(report["intervals"]):05d}.json');atomic_json(part,interval);report['intervals'].append(hosted_file(part))
            if not finished:
                before=after;owned_before=hosted_proc_snapshot(owners);sequence+=1
        report.update({'complete':True,'flush_acknowledged':True,'passed':all(hosted_read(x)['passed'] for x in report['intervals']),
            'flush_completed_monotonic_ns':time.monotonic_ns(),'observed_monitor_cpu_first':identities[str(os.getpid())],
            'observed_monitor_cpu_last':after['processes'][str(os.getpid())]})
    except BaseException as error:report['failure']={'type':type(error).__name__,'message':str(error)};report['passed']=False
    finally:
        atomic_json(report_path,report)
        ack={'terminal':hosted_file(report_path),'complete':report['complete'],'passed':report['passed'],'pid':os.getpid(),'ack_monotonic_ns':time.monotonic_ns()}
        ack_path=report_path.parent/'ACK.json';atomic_json(ack_path,ack);connection.send({'ack':ack,'ack_file':hosted_file(ack_path)});connection.close()


def hosted_owned(label,argv,cwd,environment,output,timeout,monitored=False):
    import signal
    import time
    import multiprocessing
    folder=Path(output)/label;folder.mkdir()
    atomic_json(folder/'REQUEST.json',{'argv':list(argv),'cwd':str(cwd),'environment':environment,'timeout':timeout})
    record={'request':hosted_file(folder/'REQUEST.json'),'pid':None,'exit':None,'group_drained':False,'failure':None,'monitor':None,'capture_errors':{}}
    child=monitor=connection=None
    try:
        if monitored:
            context=multiprocessing.get_context('fork');connection,peer=context.Pipe();mf=folder/'monitor';mf.mkdir()
            atomic_json(mf/'REQUEST.json',{'controller_pid':os.getpid(),'scope':'exact sibling guest monitor for '+label})
            monitor=context.Process(target=hosted_monitor_entry,args=(peer,mf,os.getpid()));monitor.start();peer.close()
            require(connection.poll(15),'Monitor initial boundary absent');ready=connection.recv()
            require(ready['ready'] is True and type(ready['pid']) is int and ready['pid']==monitor.pid,'Monitor start mismatch')
            record['monitor_start']=ready
        with (folder/'stdout').open('xb') as stdout,(folder/'stderr').open('xb') as stderr:
            record['prelaunch_monotonic_ns']=time.monotonic_ns()
            child=subprocess.Popen(argv,cwd=cwd,env=environment,stdout=stdout,stderr=stderr,start_new_session=True)
            record['launch_return_monotonic_ns']=time.monotonic_ns();record['pid']=child.pid
            identity=hosted_identity(child.pid);record['identity']=identity
            require(type(child.pid) is int and child.pid>0 and identity['parent']==os.getpid() and identity['pgid']==child.pid,'Owned worker kernel identity mismatch')
            atomic_json(folder/'START.json',{'pid':child.pid,'pgid':child.pid,'request':record['request'],'identity':identity,
                'prelaunch_monotonic_ns':record['prelaunch_monotonic_ns'],'launch_return_monotonic_ns':record['launch_return_monotonic_ns']})
            if monitored:connection.send(['worker',child.pid])
            limit=time.monotonic()+timeout
            observed=None
            while observed is None:
                observed=os.waitid(os.P_PID,child.pid,os.WEXITED|os.WNOHANG|os.WNOWAIT)
                if observed is None:require(time.monotonic()<limit,'Owned hosted child timed out');time.sleep(.05)
            record['exit_observed_monotonic_ns']=time.monotonic_ns()
            record['waitid']={key:getattr(observed,key) for key in ('si_pid','si_uid','si_signo','si_status','si_code')}
            require(observed.si_pid==child.pid,'Observed exit PID mismatch')
            record['drain_witness']=hosted_group_witness(child.pid);require(record['drain_witness']['drained'],'Owned descendants live before final flush')
            if monitored:
                record['finish_sent_monotonic_ns']=time.monotonic_ns();connection.send(['finish'])
                require(connection.poll(20),'Final monitor flush missing');receipt=connection.recv();record['ack_received_monotonic_ns']=time.monotonic_ns()
                record['monitor_pipe_receipt']=receipt;monitor.join(20)
                require(not monitor.is_alive(),'Monitor did not join')
                record['monitor']=hosted_monitor_join(mf,monitor,receipt,record)
                require(record['monitor']['drain_witness']['drained'],'Monitor group not drained')
            record['exit']=child.wait();record['reaped_monotonic_ns']=time.monotonic_ns()
            require(record['exit']==(observed.si_status if observed.si_code==os.CLD_EXITED else -observed.si_status),'Reaped status differs from retained exit observation')
            record['final_drain_witness']=hosted_group_witness(child.pid);record['group_drained']=record['final_drain_witness']['drained']
            stdout.flush();os.fsync(stdout.fileno());stderr.flush();os.fsync(stderr.fileno())
    except BaseException as error:record['failure']={'type':type(error).__name__,'message':str(error)}
    finally:
        if child is not None:
            try:
                if child.returncode is None or not hosted_group_drained(child.pid):
                    try:os.killpg(child.pid,signal.SIGKILL)
                    except ProcessLookupError:pass
                record['exit']=child.wait(timeout=15)
                record['cleanup_drain_witness']=hosted_group_witness(child.pid);record['group_drained']=record['cleanup_drain_witness']['drained']
            except BaseException as error:record['capture_errors']['worker_cleanup']={'type':type(error).__name__,'message':str(error)}
        if monitor is not None:
            try:
                if monitor.is_alive():monitor.terminate()
                monitor.join(20)
                record['monitor_cleanup']={'pid':monitor.pid,'exit':monitor.exitcode,'joined':not monitor.is_alive(),'drain_witness':hosted_group_witness(monitor.pid)}
            except BaseException as error:record['capture_errors']['monitor_cleanup']={'type':type(error).__name__,'message':str(error)}
            evidence={}
            for name in ('REQUEST.json','START.json','stdout','stderr','RESULT.json','MONITOR.json','ACK.json'):
                try:
                    if (mf/name).is_file():evidence[name]=hosted_file(mf/name)
                except BaseException as error:record['capture_errors']['monitor.'+name]={'type':type(error).__name__,'message':str(error)}
            record['available_monitor_evidence']=evidence
        if connection is not None:
            try:connection.close()
            except BaseException as error:record['capture_errors']['connection_close']={'type':type(error).__name__,'message':str(error)}
        for name in ('stdout','stderr'):
            try:
                if (folder/name).is_file():record[name]=hosted_file(folder/name)
            except BaseException as error:record['capture_errors'][name]={'type':type(error).__name__,'message':str(error)}
        atomic_json(folder/'RESULT.json',record)
    return record



def hosted_physical_install_census(site,dist,expected):
    import stat
    discovered = sorted(item.name for item in site.iterdir()
                        if item.name.lower().startswith('rdocx-') and item.name.lower().endswith('.dist-info'))
    require(discovered == [dist], 'Physical rdocx dist-info root is absent or ambiguous')
    roots = sorted({'rdocx', dist} | {Path(name).parts[0] for name in expected})
    names = []
    for name in roots:
        root = site / name
        if name not in ('rdocx', dist) and name in expected and stat.S_ISREG(root.lstat().st_mode):
            names.append(name)
            continue
        require(not root.is_symlink() and root.is_dir(), 'Physical installed distribution root is not a directory')
        for path in root.rglob('*'):
            mode = path.lstat().st_mode
            if stat.S_ISDIR(mode):
                continue
            require(stat.S_ISREG(mode), 'Physical installed distribution has an unexpected file type')
            names.append(path.relative_to(site).as_posix())
    return sorted(names)


def hosted_installed(distribution,wheel_proof):
    import base64
    import csv
    import marshal
    import importlib.util
    dist=wheel_proof['dist_info'];expected={m['name']:m for m in wheel_proof['members']};record_name=dist+'/RECORD'
    site=Path(distribution.locate_file(''))
    require(site.is_absolute() and site.resolve(strict=True)==site
            and site==Path(sysconfig.get_path('purelib')).resolve(strict=True),'Exact measurement site directory differs')
    record_path=site/record_name;record_pin=hosted_file(record_path)
    rows=list(csv.reader(io.StringIO(record_path.read_text())))
    require(all(len(r)==3 for r in rows),'Malformed installed RECORD row')
    recorded_names=[r[0] for r in rows]
    physical_names=hosted_physical_install_census(site,dist,expected)
    require(len(recorded_names)==len(set(recorded_names)) and sorted(recorded_names)==physical_names,
            'Installed RECORD differs from physical package and metadata census')
    require(set(expected)<=set(physical_names),'Installed wheel members missing')
    members=[]
    for name,encoded,size in rows:
        path=site/name
        require(Path(distribution.locate_file(name))==path,'Installed distribution record lookup differs')
        data=path.read_bytes();pin=hosted_file(path)
        require(pin['sha256']==hashlib.sha256(data).hexdigest() and pin['bytes']==len(data),'Installed held payload changed')
        if encoded:
            require(encoded.startswith('sha256=') and base64.urlsafe_b64encode(hashlib.sha256(data).digest()).decode().rstrip('=')==encoded[7:],'Installed RECORD declared hash differs')
        if size:require(size.isdecimal() and int(size)==len(data),'Installed RECORD declared size differs')
        if name==record_name:
            require(encoded==size=='','Installed RECORD self row differs');classification='installer-record'
        elif name in expected:
            item=expected[name];require(pin['sha256']==item['sha256'] and pin['bytes']==item['bytes'],'Immutable wheel-owned installed member differs');classification='wheel-owned'
            require(encoded and size,'Immutable installed row lacks declared hash/size')
        elif name==dist+'/INSTALLER':
            require(data==b'pip\n','Unknown installer');classification='pip-installer'
        elif name==dist+'/REQUESTED':
            require(data==b'','Unexpected requested marker');classification='pip-requested'
        elif name==dist+'/direct_url.json':
            url=json.loads(data);require(set(url)=={'url','archive_info'} and url['url']==Path(wheel_proof['wheel']['path']).as_uri(),'Installed wheel origin differs')
            info=url['archive_info'];require(set(info)<= {'hash','hashes'} and info,'Wheel origin hash absent')
            if 'hash' in info:require(info['hash']=='sha256='+wheel_proof['wheel']['sha256'],'Wheel origin hash differs')
            if 'hashes' in info:require(info['hashes']=={'sha256':wheel_proof['wheel']['sha256']},'Wheel origin hashes differ')
            classification='pip-origin'
        elif name.endswith('.pyc'):
            require(Path(name).parent.name=='__pycache__' and '.cpython-312.' in Path(name).name,'Unknown installed bytecode role')
            source_name=str(Path(name).parent.parent/(Path(name).name.split('.cpython-312.')[0]+'.py'))
            require(source_name in expected and data[:4]==importlib.util.MAGIC_NUMBER and len(data)>16 and int.from_bytes(data[4:8],'little')==0,'Bytecode source/header unqualified')
            source_path=Path(distribution.locate_file(source_name));source_bytes=source_path.read_bytes();stamp=source_path.stat()
            require(int.from_bytes(data[8:12],'little')==int(stamp.st_mtime)&0xffffffff and int.from_bytes(data[12:16],'little')==len(source_bytes)&0xffffffff,'Bytecode source stamp differs')
            code=marshal.loads(data[16:]);require(code==compile(source_bytes,str(source_path),'exec',dont_inherit=True,optimize=0),'Installed bytecode differs from wheel-owned source')
            classification='pip-compiled-wheel-source'
        else:raise RuntimeError('Unclassified installed RECORD member: '+name)
        members.append({'name':name,'physical':pin,'classification':classification,'declared_hash':encoded,'declared_size':size})
    require(hosted_file(record_path)==record_pin
            and hosted_physical_install_census(site,dist,expected)==physical_names,
            'Installed RECORD or physical census changed during admission')
    return {'record':record_pin,'physical_names':physical_names,'members':members}


def hosted_harvest(root, output, label):
    rows, errors = [], []
    candidates = []
    wheels = root / 'wheels'
    if wheels.is_dir():
        candidates.extend(path for path in wheels.iterdir() if path.is_file() and not path.is_symlink())
    cli = root / 'target/x86_64-unknown-linux-gnu/release/rdocx'
    if cli.is_file() and not cli.is_symlink():
        candidates.append(cli)
    for path in candidates:
        try:
            before = hosted_file(path)
            destination = output / 'artifacts' / ('available-' + before['sha256'] + '-' + path.name)
            if not destination.exists():
                with destination.open('xb') as retained:
                    retained.write(path.read_bytes()); retained.flush(); os.fsync(retained.fileno())
            copied = hosted_file(destination)
            require(hosted_file(path) == before and copied['sha256'] == before['sha256'] and copied['bytes'] == before['bytes'], 'Available artifact changed during capture')
            rows.append({'source': before, 'retained': copied, 'qualified': False})
        except BaseException as error:
            errors.append({'path': str(path), 'type': type(error).__name__, 'message': str(error)})
    record = {'phase': label, 'available_only': rows, 'capture_errors': errors, 'qualification_claim': False}
    atomic_json(output / ('AVAILABLE-ARTIFACTS-' + label + '.json'), record)
    return record


def hosted_harvest_worker_tmp(root,output,drained,deadline):
    import stat
    import time
    root=Path(root);output=Path(output)
    record={'root':str(root),'verified_group_drained':drained,'available_only':[],
            'capture_errors':[],'completed':False}
    if not drained:
        record['capture_errors'].append({'type':'OwnedGroupNotDrained','message':'Worker temporary directory left untouched'})
        atomic_json(output/'AVAILABLE-WORKER-TMP.json',record)
        return record
    destination=output/'available-tmp'
    destination.mkdir()
    entries=0;remaining=64*1024*1024
    try:
        require(not root.is_symlink() and root.is_dir(),'Exact private worker temporary directory missing')
        pending=[root]
        while pending:
            directory=pending.pop()
            with os.scandir(directory) as contents:
                for entry in contents:
                    path=Path(entry.path)
                    require(entries<512 and time.monotonic()<deadline,'Worker temporary capture deadline or entry limit reached')
                    entries+=1
                    relative=path.relative_to(root)
                    mode=path.lstat().st_mode
                    if stat.S_ISDIR(mode):
                        pending.append(path)
                        continue
                    if not stat.S_ISREG(mode):
                        record['capture_errors'].append({'path':relative.as_posix(),'type':'UnexpectedTemporaryEntry'})
                        continue
                    try:
                        with path.open('rb') as held:
                            original=os.fstat(held.fileno())
                            require(original.st_size<=remaining,'Worker temporary capture byte limit reached')
                            data=held.read(original.st_size+1)
                            finished=os.fstat(held.fileno())
                        require(time.monotonic()<deadline,'Worker capture deadline reached during held read')
                        named=path.lstat()
                        identity=lambda x:(x.st_dev,x.st_ino,x.st_mode,x.st_size,x.st_mtime_ns,x.st_ctime_ns)
                        require(identity(original)==identity(finished)==identity(named) and len(data)==original.st_size,
                                'Available worker file changed during capture')
                        retained=destination/relative
                        retained.parent.mkdir(parents=True,exist_ok=True)
                        require(time.monotonic()<deadline,'Worker capture deadline reached before retained write')
                        remaining-=len(data)
                        atomic_bytes(retained,data)
                        require(time.monotonic()<deadline,'Worker capture deadline reached during retained write')
                        saved=hosted_file(retained)
                        require(saved['sha256']==hashlib.sha256(data).hexdigest(),'Retained worker file bytes differ')
                        record['available_only'].append({'relative':relative.as_posix(),'retained':saved,'qualified':False})
                        require(time.monotonic()<deadline,'Worker capture deadline reached during verification')
                    except (OSError,RuntimeError) as error:
                        record['capture_errors'].append({'path':relative.as_posix(),'type':type(error).__name__,'message':str(error)})
        require(time.monotonic()<deadline,'Worker capture deadline reached before complete result')
        record['completed']=not record['capture_errors']
    except (OSError,RuntimeError) as error:
        record['capture_errors'].append({'type':type(error).__name__,'message':str(error)})
    atomic_json(output/'AVAILABLE-WORKER-TMP.json',record)
    return record


def hosted_admit(proof, artifact, import_product):
    facts=host_facts(); admit_host(facts)
    require(proof['schema']=='f285-observed-same-job-build-v1' and proof['independently_reviewed'] is False, 'Distinct actual observed hosted schema required')
    recipe=proof['recipe']; require(hosted_source(recipe)==hosted_read(proof['source']), 'Observed hosted source drift')
    require(hosted_setup(recipe)==hosted_read(proof['setup']), 'Actual staged provisioning drift')
    for kind in ('wheel','cli'):
        require(hosted_file(proof[kind]['path'])==proof[kind], 'Actual artifact changed')
        result=hosted_read(proof['builds'][kind]); request=hosted_read(result['request'])
        require(type(result['exit']) is int and result['exit']==0 and result['group_drained'] is True and result['failure'] is None
                and not result['capture_errors'] and request==proof['build_requests'][kind], 'Actual owned build receipt or configuration differs')
    install=hosted_read(proof['install']); require(type(install['exit']) is int and install['exit']==0 and install['group_drained'] is True
        and install['failure'] is None and not install['capture_errors'] and hosted_read(install['request'])==proof['install_request'], 'Actual owned offline install differs')
    require(proof['interpreter_sha256']==facts['executable_sha256'] and str(Path(sys.executable))==proof['measurement_python'], 'Actual measurement Python differs')
    wp=hosted_read(proof['wheel_proof']); computed=hosted_wheel(proof['wheel']['path'],proof['version'])
    require(all(wp[k]==computed[k] for k in ('wheel','members','metadata','dist_info','native_member','full_record_verified')), 'Wheel full RECORD/member witness differs')
    actual_event=hosted_read(proof['wheel_cargo_event']); source=Path(recipe['source_root'])
    capture={'root':Path(proof['wheel_cargo_event']['path']).parent/'WHEEL-CARGO','shim':actual_event['capture']['shim']}
    native_event=hosted_cargo_event(capture,source,Path(recipe['staging_root'])/'target',proof['version'],proof['ordinary_cargo_environment'],hosted_read(proof['builds']['wheel'])['pid'])
    require(native_event==actual_event['capture'] and hosted_file(actual_event['retained_cdylib']['path'])==actual_event['retained_cdylib']
            and actual_event['retained_cdylib']['sha256']==native_event['compiled_cdylib']['sha256'],'Actual wheel Cargo event or durable native changed')
    cli=Path(proof['cli']['path']); data=cli.read_bytes(); require(data[:5]==b'\x7fELF\x02' and int.from_bytes(data[18:20],'little')==62,'Actual CLI not ELF64x86_64')
    with zipfile.ZipFile(proof['wheel']['path']) as archive:
        tags=[line[5:] for name,value in computed['metadata'].items() if name.endswith('/WHEEL') for line in value.splitlines() if line.startswith('Tag: ')]
        require(any(t.startswith('cp39-abi3-') and t.endswith('x86_64') and 'linux' in t for t in tags), 'Actual ordinary wheel tag differs')
        distribution=importlib.metadata.distribution('rdocx'); payload=[n for n in archive.namelist() if n.startswith('rdocx/') and not n.endswith('/')]
        natives=[n for n in payload if n.endswith('.so')]; require(len(natives)==1,'Actual native member ambiguous')
        for name in payload: require(Path(distribution.locate_file(name)).read_bytes()==archive.read(name),'Installed wheel-owned payload differs')
    installed_census=hosted_installed(distribution,computed)
    product=importlib.import_module('rdocx') if import_product else sys.modules['rdocx']
    extension=sys.modules.get('rdocx._rdocx')
    wrapper=Path(distribution.locate_file('rdocx/__init__.py')).resolve(); native=Path(distribution.locate_file(natives[0])).resolve()
    require(Path(product.__file__).resolve()==wrapper and extension is not None
            and Path(extension.__file__).resolve()==native, 'Loaded wrapper/native differs')
    exports=sorted(name for name in dir(product) if name.startswith(('_memory','_f286','_s961')))
    extension_names=set(dir(extension))
    absent={name:name not in extension_names for name in HOSTED_F285_FORBIDDEN_NATIVE_EXPORTS}
    require(not exports and len(absent)==11 and all(absent.values()),
            'Ordinary artifact exposes private policy or diagnostic capability')
    identity={'host':facts,'wheel':proof['wheel'],'cli':proof['cli'],'wrapper':hosted_file(wrapper),'native':hosted_file(native),
              'installed_record':installed_census,'private_exports':exports,'native_exports_absent':absent,'source':proof['source'],
              'setup':proof['setup'],'builds':proof['builds'],'install':proof['install'],'wheel_cargo_event':proof['wheel_cargo_event'],
              'independently_reviewed':False}
    artifact.update(identity)
    return product,str(cli)


def hosted_worker(args):
    admission = hosted_read({'path': args.hosted_admission, 'sha256': args.hosted_admission_sha256,
                             'bytes': Path(args.hosted_admission).stat().st_size})
    case = args.hosted_f285_case
    if case.startswith('445-'):
        args.case = int(case[-1])
        args.proof = args.hosted_admission
        args.proof_sha256 = args.hosted_admission_sha256
        return hosted_execute_445(args)
    number = int(case[-1])
    original = HOSTED_F285_437[number]
    require(hashlib.sha256(original).hexdigest() == HOSTED_F285_437_PINS[number], 'Exact original437 bytes changed')
    derived = hosted_437_instrument(original, number)
    labels = hosted_437_sample_labels(number)
    samples = []
    report = {'case': case, 'complete': False, 'samples': samples, 'original_sha256': HOSTED_F285_437_PINS[number],
              'independently_reviewed': False, 'failure': None}
    destination = Path(args.output)
    destination.mkdir()
    (destination / 'ORIGINAL.py').write_bytes(original)
    (destination / 'INSTRUMENTED.py').write_bytes(derived)
    namespace = {'__name__': '__main__'}
    def record(start, finish, iterations):
        index = len(samples)
        require(index < len(labels), 'Unexpected original437 clock sample')
        label, count, role = labels[index]
        require(iterations == count and finish > start, 'Original437 sample shape differs')
        samples.append({'label': label, 'role': role, 'original_iterations': iterations,
                        'start_seconds': start, 'end_seconds': finish, 'ms_per_call': 1000 * (finish - start) / iterations})
    fixture_records = []
    def capture_fixture(data, styles):
        require(type(data) is bytes and styles in (0, 2000), 'Original generated fixture shape differs')
        path = destination / f'fixture-{len(fixture_records):02d}-styles-{styles}.docx'
        path.write_bytes(data)
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            require(archive.testzip() is None, 'Original generated fixture CRC differs')
            styles_data = archive.read('word/styles.xml')
        fixture_records.append({'styles': styles, 'file': hosted_file(path),
            'styles_xml_bytes': len(styles_data), 'styles_xml_sha256': hashlib.sha256(styles_data).hexdigest()})
        return data
    namespace['_f285_capture_fixture'] = capture_fixture
    namespace['_f285_closed_sample'] = record
    code = 2
    try:
        initial_identity = {}
        hosted_admit(admission, initial_identity, True)
        report['before_identity'] = initial_identity
        try:
            with (destination / 'original.stdout').open('x') as stdout:
                with contextlib.redirect_stdout(stdout):
                    exec(compile(derived, '<pinned-original437>', 'exec'), namespace)
        except SystemExit as outcome:
            require(type(outcome.code) is int and outcome.code in (0, 1), 'Original437 exit malformed')
            code = outcome.code
        require(len(samples) == len(labels), 'Incomplete original437 samples')
        thresholds = hosted_437_scored(number, samples, namespace)
        require(code == (0 if all(thresholds.values()) else 1), 'Original437 scorer disagrees')
        final_identity = {}
        hosted_admit(admission, final_identity, False)
        report['after_identity'] = final_identity
        require(final_identity == initial_identity, 'Hosted installed/source identity changed across original437')
        if number == 1:
            require(len(fixture_records) == 12 and [x['styles'] for x in fixture_records] == [0, 2000] * 6,
                    'Complete original437 generated fixture census differs')
            report['actual_original_styles_bytes'] = namespace['sizes']
        report.update({'complete': True, 'thresholds': thresholds, 'original_exit': code})
    except BaseException as error:
        report['failure'] = {'type': type(error).__name__, 'message': str(error)}
        code = 2
    finally:
        report['generated_original_fixtures'] = fixture_records
        report['exit_code'] = code
        atomic_json(destination / 'report.json', report)
    return code


def hosted_proc_table(owners=()):
    import time
    processes, missed = {}, []
    for entry in Path('/proc').iterdir():
        if not entry.name.isdecimal():
            continue
        try:
            start_observation = time.monotonic()
            text = (entry / 'stat').read_text()
            end = text.rindex(')'); values = text[end + 2:].split()
            pid = int(entry.name)
            row = {'pid': pid, 'name': text[text.index('(') + 1:end], 'state': values[0],
                   'parent': int(values[1]), 'pgid': int(values[2]), 'utime': int(values[11]),
                   'stime': int(values[12]), 'start': int(values[19]), 'threads': [], 'thread_gaps': [],
                   'stat_observed_monotonic': time.monotonic(), 'observation_begin': start_observation}
            processes[str(pid)] = row
        except (FileNotFoundError, ProcessLookupError, PermissionError) as error:
            missed.append({'pid': entry.name, 'error': type(error).__name__})
            continue
        if (owners and row['pgid']==owners[0]) or row['pid'] in owners:
            try:
                for task in (entry / 'task').iterdir():
                    try:
                        raw = (task / 'stat').read_text()
                    except (FileNotFoundError, ProcessLookupError, PermissionError) as error:
                        row['thread_gaps'].append({'tid': task.name, 'error': type(error).__name__})
                        continue
                    tail = raw[raw.rindex(')') + 2:].split()
                    row['threads'].append({'tid': int(task.name), 'start': int(tail[19]), 'state': tail[0], 'utime':int(tail[11]), 'stime':int(tail[12])})
            except (FileNotFoundError, ProcessLookupError, PermissionError) as error:
                row['thread_gaps'].append({'tid': None, 'error': type(error).__name__})
        row['observation_end'] = time.monotonic()
    return {'processes': processes, 'missed': missed}


def hosted_snapshot_valid(row):
    import math
    require(not row['errors'] and row['cpu_begin'] <= row['cpu_end'] <= row['monotonic_end']
            and row['ticks_per_second'] > 0 and all(v >= 0 for v in row['cpu'])
            and math.isfinite(row['pressure_some_avg10']) and row['pressure_some_avg10'] >= 0,
            'Complete valid guest observation required')


def hosted_deltas(before, after):
    hosted_snapshot_valid(before); hosted_snapshot_valid(after)
    require(len(before['cpu']) == len(after['cpu']) and before['ticks_per_second'] == after['ticks_per_second'], 'CPU accounting shape changed')
    delta = [end - start for start, end in zip(before['cpu'], after['cpu'], strict=True)]
    require(all(value >= 0 for value in delta), 'An individual guest CPU counter regressed')
    for pid, left in before['processes'].items():
        right = after['processes'].get(pid)
        if right is not None:
            require((left['pid'], left['start'], left['pgid']) == (right['pid'], right['start'], right['pgid']), 'Observed PID identity replaced')
    return delta


def hosted_runnable(row,owners,identities):
    first,last=row['thread_before']['processes'],row['thread_after']['processes'];evidence=[];count=0
    require(all(str(pid) in first and str(pid) in last for pid in owners),'Required runnable owner absent')
    for pid,left in first.items():
        right=last.get(pid)
        if right is None:continue
        require(all(left[k]==right[k] for k in ('pid','pgid','start')),'Sampled runnable process identity replaced')
        if not (hosted_owned_role(first,int(pid),owners,identities) and hosted_owned_role(last,int(pid),owners,identities)):continue
        a={x['tid']:x for x in left['threads']};b={x['tid']:x for x in right['threads']}
        selected=[]
        for tid,one in a.items():
            two=b.get(tid)
            if two is None:continue
            require(one['start']==two['start'],'Sampled thread identity replaced')
            require(left['observation_end']<=row['runnable_begin']<=row['runnable_end']<=right['observation_begin'],'Runnable bracket absent')
            if one['state']==two['state']=='R':count+=1;selected.append({'before':one,'after':two})
        evidence.append({'process_before':left,'process_after':right,'credited_R_intersection':selected})
    return {'observed_runnable_threads':count,'positive_owner_evidence':evidence}


def hosted_monitor_entry(connection,folder,controller_pid):
    import time
    import resource
    os.setsid();request=hosted_file(folder/'REQUEST.json');identity=hosted_identity(os.getpid())
    atomic_json(folder/'START.json',{'pid':os.getpid(),'pgid':os.getpgrp(),'identity':identity,'request':request,'monotonic_ns':time.monotonic_ns()})
    result={'pid':os.getpid(),'pgid':os.getpgrp(),'identity':identity,'request':request,'exit':2,'failure':None}
    with (folder/'stdout').open('xb') as stdout,(folder/'stderr').open('xb') as stderr:
        os.dup2(stdout.fileno(),1);os.dup2(stderr.fileno(),2)
        try:hosted_monitor(connection,folder/'MONITOR.json',controller_pid);result['exit']=0
        except BaseException as error:result['failure']={'type':type(error).__name__,'message':str(error)}
        finally:
            usage=resource.getrusage(resource.RUSAGE_SELF);result['observed_monitor_usage_seconds']={'user':usage.ru_utime,'system':usage.ru_stime}
            stdout.flush();os.fsync(stdout.fileno());stderr.flush();os.fsync(stderr.fileno())
            result['streams']={name:hosted_file(folder/name) for name in ('stdout','stderr')};result['end_monotonic_ns']=time.monotonic_ns()
            for name in ('START.json','MONITOR.json','ACK.json'):
                if (folder/name).is_file():result[name]=hosted_file(folder/name)
            atomic_json(folder/'RESULT.json',result)
    raise SystemExit(result['exit'])


def hosted_group_drained(pgid):
    return hosted_group_witness(pgid)['drained']


def hosted_budget(deadline, requested):
    import time
    remaining = deadline - time.monotonic() - 120
    require(remaining > 0, 'Controller reached protected cleanup reserve')
    return min(requested, remaining)


def hosted_setup(recipe):
    setup=Path(recipe['setup_root']);source=Path(recipe['source_root'])
    require(setup.is_absolute() and setup!=Path(recipe['staging_root']) and setup.parent==Path(recipe['staging_root']).parent,'Exact separate setup root required')
    terminal=setup/'SETUP-RESULTS.json';pin={'path':str(terminal),'bytes':terminal.stat().st_size,'sha256':recipe['setup_receipt_sha256']}
    value=hosted_read(pin);require(value['schema']=='f285-hosted-setup-v1' and value['complete'] is True,'Provisioning incomplete')
    labels=('rustup-install','cargo-path','rustc-path','cargo-version','rustc-version','build-venv','maturin-download','maturin-install','maturin-version')
    require(set(value['stages'])==set(labels),'Exact setup stage census required')
    for key in ('maturin','maturin_wheel','requirements','python','cargo','rustc'):
        item=value[key];path=Path(item['path'])
        require((key in ('requirements','maturin_wheel') and path.parent==setup)
            or (key=='python' and str(path)==recipe['python'])
            or (key=='maturin' and path==Path(recipe['python']).parent/'maturin')
            or (key in ('cargo','rustc') and str(path)==recipe[key]),'Setup artifact outside admitted role')
        require(path.is_absolute() and path.stat().st_size==item['bytes'] and sha(path)==item['sha256'],'Setup artifact bytes changed')
    require(value['maturin_wheel']['sha256']=='4667ef609ab446c1b5e0bfe4f9fb99699ab6d8548433f8d1a684256e0b67217f'
        and Path(value['requirements']['path']).read_text()=='maturin==1.13.3 --hash=sha256:4667ef609ab446c1b5e0bfe4f9fb99699ab6d8548433f8d1a684256e0b67217f\n'
        and value['python_version'].startswith('3.12.13') and value['python_abi'],'Actual setup dependency/interpreter pin differs')
    selected={};environments=[]
    for label in labels:
        result_pin=value['stages'][label];require(Path(result_pin['path'])==setup/label/'RESULT.json','Setup result path differs')
        result=hosted_read(result_pin)
        require(type(result['exit']) is int and result['exit']==0 and result['group_drained'] is True and result['failure'] is None,'Setup owned stage failed')
        members=result['members'];require(len(members)==4 and {m['path'] for m in members}=={str(setup/label/name) for name in ('REQUEST.json','START.json','stdout','stderr')},'Setup member census differs')
        pins={Path(m['path']).name:m for m in members}
        for item in members:require(hosted_file(item['path'])==item,'Setup stage member changed')
        request=hosted_read(pins['REQUEST.json']);start=hosted_read(pins['START.json'])
        require(type(start['pid']) is int and start['pid']>0 and type(start['pgid']) is int and start['pgid']==start['pid']
            and type(start['monotonic_ns']) is int and start['monotonic_ns']>0
            and type(result['monotonic_ns']) is int and result['monotonic_ns']>=start['monotonic_ns'] and request['cwd']==str(source),'Actual setup start/cwd differs')
        selected[label]={'request':request,'stdout':Path(pins['stdout']['path']).read_text().strip()};environments.append(request['env'])
    require(all(e==environments[0] for e in environments),'Setup environment differs between stages')
    rustup=selected['rustup-install']['request']['argv'][0];toolchain='1.97.1-x86_64-unknown-linux-gnu';python=recipe['python']
    pip=[python,'-m','pip','--isolated','--disable-pip-version-check','--no-cache-dir']
    expected={
        'rustup-install':([rustup,'toolchain','install',toolchain,'--profile','minimal'],600),
        'cargo-path':([rustup,'which','--toolchain',toolchain,'cargo'],20),
        'rustc-path':([rustup,'which','--toolchain',toolchain,'rustc'],20),
        'cargo-version':([recipe['cargo'],'--version'],20),
        'rustc-version':([recipe['rustc'],'--version','--verbose'],20),
        'build-venv':([selected['build-venv']['request']['argv'][0],'-m','venv',str(Path(python).parent.parent)],90),
        'maturin-download':(pip+['download','--only-binary=:all:','--no-deps','--require-hashes','--dest',str(setup),'--requirement',value['requirements']['path']],240),
        'maturin-install':(pip+['install','--no-index','--no-deps','--require-hashes','--find-links',str(setup),'--requirement',value['requirements']['path']],120),
        'maturin-version':([value['maturin']['path'],'--version'],20)}
    require(Path(rustup).is_absolute() and Path(expected['build-venv'][0][0]).is_absolute()
        and Path(expected['build-venv'][0][0]).resolve(strict=True)==Path(python).resolve(strict=True),'Actual setup bootstrap interpreter differs')
    for label,(argv,timeout) in expected.items():
        request=selected[label]['request'];require(request['argv']==argv and type(request['timeout_seconds']) is int and request['timeout_seconds']==timeout,'Actual setup request role differs: '+label)
    require(selected['cargo-path']['stdout']==recipe['cargo'] and selected['rustc-path']['stdout']==recipe['rustc']
        and selected['cargo-version']['stdout'].startswith('cargo 1.97.1 ')
        and selected['rustc-version']['stdout'].startswith('rustc 1.97.1 ')
        and '\nhost: x86_64-unknown-linux-gnu\n' in '\n'+selected['rustc-version']['stdout']+'\n'
        and '\nrelease: 1.97.1\n' in '\n'+selected['rustc-version']['stdout']+'\n'
        and selected['maturin-version']['stdout']=='maturin 1.13.3','Actual setup version/path stdout differs')
    return {'terminal':pin,'value':value}


def hosted_wheel(wheel,version):
    import base64
    import csv
    import email.parser
    path=Path(wheel)
    with path.open('rb') as held:
        before=os.fstat(held.fileno());payload=held.read();after=os.fstat(held.fileno());named=path.stat()
    identity=lambda s:(s.st_dev,s.st_ino,s.st_mode,s.st_size,s.st_mtime_ns,s.st_ctime_ns)
    require(identity(before)==identity(after)==identity(named),'Wheel snapshot identity changed')
    pin={'path':str(wheel),'bytes':len(payload),'sha256':hashlib.sha256(payload).hexdigest()};members=[];metadata={}
    with zipfile.ZipFile(io.BytesIO(payload)) as archive:
        names=archive.namelist();require(len(names)==len(set(names)) and archive.testzip() is None,'Wheel member uniqueness/CRC differs')
        files=[n for n in names if not n.endswith('/')];dist=f'rdocx-{version}.dist-info'
        require({Path(n).parts[0] for n in files if Path(n).parts[0].endswith('.dist-info')}=={dist},'Unrelated wheel distribution directory')
        require(all(not Path(n).is_absolute() and '..' not in Path(n).parts for n in files),'Wheel member escapes root')
        for kind in ('WHEEL','METADATA','RECORD'):
            require([n for n in files if n.endswith('.dist-info/'+kind)]==[dist+'/'+kind],'Wheel metadata role ambiguous or unrelated')
            metadata[dist+'/'+kind]=archive.read(dist+'/'+kind).decode()
        message=email.parser.Parser().parsestr(metadata[dist+'/METADATA'])
        require(message.get_all('Name')==['rdocx'] and message.get_all('Version')==[version],'Ordinary distribution identity differs')
        tags=email.parser.Parser().parsestr(metadata[dist+'/WHEEL']).get_all('Tag',[])
        require(tags and all(t.startswith('cp39-abi3-') and t.endswith('x86_64') and 'linux' in t for t in tags),'Ordinary CP39 abi3 Linux wheel tags differ')
        rows=list(csv.reader(io.StringIO(metadata[dist+'/RECORD'])))
        require(all(len(r)==3 for r in rows) and len(rows)==len({r[0] for r in rows}) and {r[0] for r in rows}==set(files),'Wheel RECORD/member census differs')
        for name,encoded,size in rows:
            data=archive.read(name)
            if name==dist+'/RECORD':require(encoded==size=='','Wheel RECORD self row differs')
            else:require(encoded.startswith('sha256=') and base64.urlsafe_b64encode(hashlib.sha256(data).digest()).decode().rstrip('=')==encoded[7:]
                and size.isdecimal() and int(size)==len(data),'Wheel RECORD payload differs')
            members.append({'name':name,'bytes':len(data),'sha256':hashlib.sha256(data).hexdigest()})
        natives=[n for n in files if n.startswith('rdocx/_rdocx') and n.endswith('.so')];require(len(natives)==1,'Wheel extension ambiguous')
        native=archive.read(natives[0]);require(native[:5]==b'\x7fELF\x02' and len(native)>=20 and native[5]==1 and int.from_bytes(native[18:20],'little')==62,'Wheel extension not ELF64 little-endian x86_64')
    require(hosted_file(wheel)==pin,'Named wheel changed after snapshot')
    return {'wheel':pin,'members':members,'metadata':metadata,'dist_info':dist,'native_member':natives[0],'full_record_verified':True}


def hosted_cargo_capture(root, out, recipe, environment):
    folder = root / 'cargo-shim'; folder.mkdir()
    capture = out / 'WHEEL-CARGO'; capture.mkdir()
    python = recipe['python']; require('\n' not in python and ' ' not in python, 'Executable shebang path cannot be represented')
    shim = folder / 'cargo'
    shim.write_text('#!' + python + '\n' + HOSTED_F285_CARGO_SHIM)
    shim.chmod(0o700)
    controlled = dict(environment)
    controlled.update({'CARGO':str(shim), 'PATH':str(folder) + os.pathsep + environment['PATH'],
        'F285_CAPTURE_ROOT':str(capture), 'F285_CAPTURE_REAL_CARGO':recipe['cargo'],
        'F285_CAPTURE_ORIGINAL_PATH':environment['PATH'], 'F285_CAPTURE_ORIGINAL_CARGO':json.dumps(environment.get('CARGO'))})
    return {'environment':controlled, 'root':capture, 'shim':hosted_file(shim)}


def hosted_cargo_event(capture,source,target,version,ordinary_environment,outer_pid):
    records=[];events=[];children=sorted(Path(capture['root']).iterdir())
    require(type(outer_pid) is int and outer_pid>0 and children,'Actual wheel owner and real Cargo invocations required')
    for folder in children:
        require(folder.is_dir() and not folder.is_symlink() and folder.name.isdecimal(),'Unexpected Cargo capture member')
        request_pin,result_pin,start_pin=[hosted_file(folder/name) for name in ('REQUEST.json','RESULT.json','START.json')]
        request,result,start=[hosted_read(pin) for pin in (request_pin,result_pin,start_pin)]
        require(result['capture_complete'] is True and type(result['actual_exit']) is int and result['actual_exit']==0
            and not result['capture_errors'] and result['argv']==request['argv'] and result['environment']==request['environment']
            and request['argv'][0]==ordinary_environment['cargo_path'] and result['request']==start['request']==request_pin,
            'Actual Cargo child/capture did not qualify')
        require(type(start['pid']) is int and start['pid']>0 and start['pid']==result['pid']
            and type(start['shim_pid']) is int and start['shim_pid']>0 and start['shim_pid']==result['shim_pid']==int(folder.name)
            and start['cargo_executable']==result['cargo_executable']==hosted_file(ordinary_environment['cargo_path'])
            and start['prelaunch_monotonic_ns']<=start['launch_monotonic_ns']<=result['exit_monotonic_ns'],'Actual Cargo start/result differs')
        process=start['physical_process'];require(process is not None and process['pid']==start['pid'] and process['parent']==start['shim_pid']
            and process['pgid']==outer_pid and type(process['start']) is int and process['start']>0,'Actual Cargo physical process ownership missing')
        child_env=request['environment'];require(child_env['PATH']==ordinary_environment['PATH'] and child_env.get('CARGO')==ordinary_environment.get('CARGO')
            and not any(k.startswith('F285_CAPTURE_') for k in child_env)
            and all(child_env.get(k)==v for k,v in ordinary_environment.items() if k!='cargo_path'),'Capture routing escaped original Cargo environment')
        stream=result['streams']['stdout'];pin=hosted_file(folder/'stdout')
        require(pin['bytes']==stream['total_bytes']==stream['retained_bytes'] and pin['sha256']==stream['full_sha256'],'Cargo stdout capture incomplete')
        row={'request':request_pin,'start':start_pin,'result':result_pin,'stdout':pin};records.append(row)
        raw=Path(pin['path']).read_bytes();require(hashlib.sha256(raw).hexdigest()==pin['sha256'],'Captured Cargo stream changed before parsing')
        for line in raw.splitlines():
            try:event=json.loads(line)
            except (json.JSONDecodeError,UnicodeDecodeError):continue
            if event.get('reason')=='compiler-artifact' and event.get('manifest_path')==str(source/'crates/rdocx-py/Cargo.toml'):
                events.append({'event':event,'cargo':row,'request_value':request})
    require(len(events)==1,'One fresh real wheel compiler-artifact event required')
    selected=events[0];request=selected.pop('request_value');argv=request['argv'];require(argv[1]=='rustc' and Path(request['cwd'])==source,'Actual Cargo compile command/cwd differs')
    for flag in ('--locked','--offline','--release'):require(argv.count(flag)==1,'Actual Cargo compile guard missing/duplicated: '+flag)
    def option(name):
        values=[]
        for index,arg in enumerate(argv):
            if arg==name:require(index+1<len(argv),'Missing Cargo option value');values.append(argv[index+1])
            elif arg.startswith(name+'='):values.append(arg[len(name)+1:])
        require(len(values)==1,'Cargo option missing/duplicated: '+name);return values[0]
    require(option('--jobs')=='2' and option('--target')=='x86_64-unknown-linux-gnu'
        and option('--message-format')=='json-render-diagnostics'
        and Path(option('--manifest-path')).resolve()==source/'crates/rdocx-py/Cargo.toml','Effective actual Cargo options differ')
    event=selected['event'];profile=event['profile'];actual=event['target']
    require(event['package_id']=='path+'+(source/'crates/rdocx-py').as_uri()+'#'+version and actual['name']=='_rdocx'
        and actual['kind']==['cdylib','rlib'] and actual['crate_types']==['cdylib','rlib'] and actual['src_path']==str(source/'crates/rdocx-py/src/lib.rs')
        and event['features']==['extension-module'] and event['fresh'] is False and profile['opt_level']=='3'
        and profile['debug_assertions'] is False and profile['overflow_checks'] is False and profile['test'] is False
        and profile['debuginfo'] in (None,0),'Wheel compiler artifact package/profile/features differ')
    libraries=[Path(name) for name in event['filenames'] if name.endswith('.so')]
    require(len(libraries)==1 and libraries[0].is_relative_to(target/'x86_64-unknown-linux-gnu/release'),'Actual wheel cdylib outside target')
    selected['compiled_cdylib']=hosted_file(libraries[0]);selected['all_invocations']=records;selected['shim']=capture['shim']
    return selected


def hosted_missing_cache(diagnostic, lock_packages, source):
    """Admit only the two offline diagnostics that mean a locked registry input is not cached.

    A cached index without the crate archive fails to download it. A runner with no cached
    index fails earlier, at resolution, naming the registry package a workspace member needs.
    """
    registry = {(row['name'], row['version']) for row in lock_packages if row.get('source', '').startswith('registry+')}
    members = {(row['name'], row['version']) for row in lock_packages if 'source' not in row}
    archive = re.fullmatch(r"error: failed to download `([A-Za-z0-9_-]+) v([^`\r\n]+)`\n\nCaused by:\n  attempting to make an HTTP request, but --offline was specified", diagnostic)
    if archive is not None:
        return (archive[1], archive[2]) in registry
    index = re.fullmatch(r"error: no matching package named `([A-Za-z0-9_-]+)` found\nlocation searched: crates\.io index\n"
                         r"required by package `([A-Za-z0-9_-]+) v([^ `\r\n]+) \(([^`\r\n]+)\)`\n"
                         r"note: offline mode \(via `--offline`\) can sometimes cause surprising resolution failures\n"
                         r"help: if this error is too confusing you may wish to retry without `--offline`", diagnostic)
    if index is None:
        return False
    member = Path(index[4])
    return (any(name == index[1] for name, _ in registry) and (index[2], index[3]) in members
            and member.is_absolute() and member.resolve().is_relative_to(Path(source).resolve()) and (member / 'Cargo.toml').is_file())


def hosted_main():
    import time
    import tomllib
    controller_deadline = time.monotonic() + 310 * 60
    parser = argparse.ArgumentParser(description='Separate observed same-job hosted F285 route, not old strict proof admission')
    parser.add_argument('--hosted-f285', action='store_true')
    parser.add_argument('--hosted-recipe')
    parser.add_argument('--hosted-recipe-sha256')
    parser.add_argument('--hosted-f285-case', choices=HOSTED_F285_ORDER)
    parser.add_argument('--hosted-admission')
    parser.add_argument('--hosted-admission-sha256')
    parser.add_argument('--output', required=True)
    args = parser.parse_args()
    require(sys.flags.isolated and sys.dont_write_bytecode and not sys.flags.optimize, 'Exact isolated hosted invocation required')
    if args.hosted_f285_case:
        require(not args.hosted_f285 and not args.hosted_recipe and not args.hosted_recipe_sha256
                and args.hosted_admission and args.hosted_admission_sha256, 'Internal hosted worker arguments differ')
        return hosted_worker(args)
    require(args.hosted_f285 and args.hosted_recipe and args.hosted_recipe_sha256
            and not args.hosted_admission and not args.hosted_admission_sha256, 'Explicit separate hosted recipe required')
    require('rdocx' not in sys.modules, 'Hosted controller must not import product')
    recipe_path = Path(args.hosted_recipe)
    recipe = hosted_read({'path':str(recipe_path),'bytes':recipe_path.stat().st_size,'sha256':args.hosted_recipe_sha256})
    require(recipe['schema'] == 'f285-hosted-recipe-v1' and re.fullmatch('[0-9a-f]{40}', recipe['source_commit'])
            and re.fullmatch('[0-9a-f]{40}', recipe['source_tree']) and all(isinstance(recipe[k], str) and recipe[k].isdigit() and int(recipe[k]) > 0 for k in ('run_id', 'run_attempt')),
            'Hosted recipe/source identity malformed')
    require(Path(sys.executable) == Path(recipe['python']) and sys.version_info[:3] == (3, 12, 13), 'Exact tool-venv CP312.13 required')
    require(platform.system() == 'Linux' and platform.machine() == 'x86_64', 'Native Linuxx86_64 required')
    for key, name in [('source_commit', 'GITHUB_SHA'), ('source_ref', 'GITHUB_REF'), ('workflow_sha', 'GITHUB_WORKFLOW_SHA'), ('run_id', 'GITHUB_RUN_ID'), ('run_attempt', 'GITHUB_RUN_ATTEMPT')]:
        require(recipe[key] == os.environ[name], 'Actual normal CI run/source differs')
    root, source, out = Path(recipe['staging_root']), Path(recipe['source_root']), Path(args.output)
    require(source == Path(os.environ['GITHUB_WORKSPACE']) and Path(__file__).resolve() == source / 'scripts/benchmark_f283.py', 'Hosted committed runner path differs')
    require(root.is_absolute() and out.is_absolute() and root.parent == out.parent and root != out
            and not root.exists() and not out.exists() and not root.is_relative_to(source) and not out.is_relative_to(source), 'Fresh outside staging/results siblings required')
    out.mkdir()
    summary = {'schema': 'f285-hosted-results-v1', 'complete': False, 'failure': None, 'stages': {}, 'workers': [],
               'independently_reviewed': False, 'F285_qualified': False, 'final_acceptance': False,
               'host_scope': 'dedicated guest only; hypervisor contention and sub-tick CPU not observable'}
    exit_code = 2
    import signal
    previous_handlers = {sig: signal.signal(sig, lambda signum, frame: (_ for _ in ()).throw(KeyboardInterrupt('hosted controller cancelled')))
                         for sig in (signal.SIGINT, signal.SIGTERM, signal.SIGHUP)}
    try:
        (out / 'artifacts').mkdir()
        root.mkdir()
        (root / 'target').mkdir(); (root / 'tmp').mkdir(); (root / 'wheels').mkdir()
        actual_setup = hosted_setup(recipe)
        atomic_json(out / 'SETUP-ADMISSION.json', actual_setup)
        uname = os.uname()
        atomic_json(out / 'HOST.json', {'uname': list(uname), 'kernel_release': uname.release, 'cpu_count': os.cpu_count(),
            'cpuinfo': Path('/proc/cpuinfo').read_text(), 'sysconfig_platform': sysconfig.get_platform(),
            'python': sys.version, 'python_executable': sys.executable, 'setup': hosted_file(out / 'SETUP-ADMISSION.json'),
            'hypervisor_and_physical_contention_observable': False})
        initial = hosted_source(recipe)
        atomic_json(out / 'SOURCE.json', initial)
        atomic_json(out / 'RECIPE.json', recipe)
        for name in ('cargo', 'rustc'):
            require(Path(recipe[name]).is_absolute() and Path(recipe[name]).is_file(), 'Pinned native tool path missing')
        env = {'HOME': str(Path.home()), 'PATH': str(Path(recipe['cargo']).parent) + ':/usr/bin:/bin', 'LC_ALL': 'C',
               'CARGO_HOME': str(Path.home() / '.cargo'), 'CARGO_TARGET_DIR': str(root / 'target'), 'CARGO_BUILD_JOBS': '2',
               'RUST_MIN_STACK': '8388608', 'RUSTC': recipe['rustc'], 'TMPDIR': str(root / 'tmp'), 'PYO3_PYTHON': recipe['python'],
               'CARGO_NET_OFFLINE': 'true', 'CARGO_NET_RETRY': '0', 'CARGO_TERM_COLOR': 'never', 'PIP_DISABLE_PIP_VERSION_CHECK': '1'}
        for config_root in [Path(env['CARGO_HOME']), *[p / '.cargo' for p in [source, *source.parents]]]:
            require(not any((config_root / name).exists() for name in ('config', 'config.toml')), 'Unexpected Cargo configuration')
        profile = tomllib.loads((source / 'Cargo.toml').read_text())['profile']['release']
        require(profile == {'opt-level': 3, 'lto': 'fat', 'codegen-units': 1, 'strip': 'symbols'}, 'Ordinary release profile differs')
        def run(label, argv, timeout=1800):
            result = hosted_owned(label, argv, source, env, out, hosted_budget(controller_deadline, timeout))
            summary['stages'][label] = result
            hosted_harvest(root, out, label)
            require(result['exit'] == 0 and type(result['exit']) is int and result['failure'] is None and result['group_drained'], 'Owned preflight/build/install failed: ' + label)
            return result
        tools = {}
        for label, argv, expected in [('RUSTC', [recipe['rustc'], '--version'], 'rustc 1.97.1'),
                                      ('CARGO', [recipe['cargo'], '--version'], 'cargo 1.97.1'),
                                      ('MATURIN', [actual_setup['value']['maturin']['path'], '--version'], 'maturin 1.13.3')]:
            result = run(label, argv, 60)
            value = Path(result['stdout']['path']).read_text().strip()
            require(value.startswith(expected), 'Hosted actual tool version differs')
            tools[label] = {'argv': argv, 'actual_version': value, 'result': result,
                            'executable': hosted_file(str(Path(argv[0]).resolve()))}
            if label == 'MATURIN':
                tools[label]['actual_maturin_binary'] = actual_setup['value']['maturin']
        atomic_json(out / 'TOOLS.json', tools)
        lock_before = hosted_file(source / 'Cargo.lock')
        fetch = None
        try:
            fetch = hosted_owned('FETCH-OFFLINE', [recipe['cargo'], 'fetch', '--locked', '--offline', '--target', 'x86_64-unknown-linux-gnu'],
                source, env, out, hosted_budget(controller_deadline, 900))
            summary['stages']['FETCH-OFFLINE'] = fetch
        finally:
            require(hosted_file(source / 'Cargo.lock') == lock_before, 'Offline preflight changed Cargo.lock')
        require(fetch['failure'] is None and not fetch['capture_errors'] and fetch['group_drained'], 'Offline cache preflight incomplete')
        if fetch['exit'] != 0:
            diagnostic = Path(fetch['stderr']['path']).read_text().strip()
            lock_packages = tomllib.loads((source / 'Cargo.lock').read_text())['package']
            require(recipe['locked_fetch_network_authorized'] is True and hosted_missing_cache(diagnostic, lock_packages, source),
                    'Offline failure is not the literal approved locked-registry missing-cache diagnostic')
            fetch_env = dict(env); fetch_env['CARGO_NET_OFFLINE'] = 'false'
            fetched = None
            try:
                fetched = hosted_owned('FETCH-LOCKED-ONCE', [recipe['cargo'], 'fetch', '--locked', '--target', 'x86_64-unknown-linux-gnu'],
                    source, fetch_env, out, hosted_budget(controller_deadline, 900))
                summary['stages']['FETCH-LOCKED-ONCE'] = fetched
            finally:
                require(hosted_file(source / 'Cargo.lock') == lock_before, 'Single online preflight changed Cargo.lock')
            require(type(fetched['exit']) is int and fetched['exit'] == 0 and fetched['group_drained'] and fetched['failure'] is None and not fetched['capture_errors'], 'Single bounded locked fetch failed')
        wheel_capture = hosted_cargo_capture(root, out, recipe, env)
        wheel_environment = wheel_capture['environment']
        # The shim forwards Cargo output bytes unchanged, inherited stderr/stdin,
        # actual arguments and stripped original environment to pinned Cargo.
        # It must genuinely intercept Maturin, or event admission fails closed.
        wheel_build = hosted_owned('WHEEL-BUILD', [actual_setup['value']['maturin']['path'], 'build', '--release', '--locked', '--offline', '--jobs', '2',
            '--target', 'x86_64-unknown-linux-gnu', '--manifest-path', str(source / 'crates/rdocx-py/Cargo.toml'),
            '--interpreter', recipe['python'], '--out', str(root / 'wheels')], source, wheel_environment, out, hosted_budget(controller_deadline, 3600))
        summary['stages']['WHEEL-BUILD'] = wheel_build
        hosted_harvest(root, out, 'WHEEL-BUILD')
        require(type(wheel_build['exit']) is int and wheel_build['exit'] == 0 and wheel_build['failure'] is None
                and not wheel_build['capture_errors'] and wheel_build['group_drained'], 'Actual Maturin build did not complete')
        package_version = tomllib.loads((source / 'Cargo.toml').read_text())['workspace']['package']['version']
        captured_cargo = hosted_cargo_event(wheel_capture, source, root / 'target', package_version, dict(env, cargo_path=recipe['cargo']),wheel_build['pid'])
        compiled_copy = out / 'artifacts' / 'compiled-lib_rdocx.so'
        shutil.copyfile(captured_cargo['compiled_cdylib']['path'], compiled_copy)
        require(sha(compiled_copy) == captured_cargo['compiled_cdylib']['sha256'], 'Durable compiler cdylib copy differs')
        atomic_json(out / 'WHEEL-CARGO-EVENT.json', {'capture': captured_cargo, 'retained_cdylib': hosted_file(compiled_copy)})
        cli_build = run('CLI-BUILD', [recipe['cargo'], 'build', '--release', '--locked', '--offline', '--jobs', '2',
            '--target', 'x86_64-unknown-linux-gnu', '-p', 'rdocx-cli', '--message-format=json-render-diagnostics'], 3600)
        cli_events = []
        for line in Path(cli_build['stdout']['path']).read_text().splitlines():
            try:
                event = json.loads(line)
            except json.JSONDecodeError:
                continue
            if event.get('reason') == 'compiler-artifact' and event.get('target', {}).get('name') == 'rdocx' and event.get('target', {}).get('kind') == ['bin']:
                cli_events.append(event)
        require(len(cli_events) == 1 and cli_events[0]['profile']['opt_level'] == '3' and cli_events[0]['profile']['debug_assertions'] is False and cli_events[0]['profile']['test'] is False
                and cli_events[0]['executable'] == str(root / 'target/x86_64-unknown-linux-gnu/release/rdocx'), 'Actual CLI release compiler event differs')
        atomic_json(out / 'CLI-ARTIFACT-EVENT.json', cli_events[0])
        wheels = list((root / 'wheels').glob('*.whl'))
        require(len(wheels) == 1, 'One actual ordinary wheel required')
        wheel = out / 'artifacts' / wheels[0].name
        shutil.copyfile(wheels[0], wheel)
        cli = out / 'artifacts' / 'rdocx'
        shutil.copyfile(root / 'target/x86_64-unknown-linux-gnu/release/rdocx', cli); cli.chmod(0o755)
        require(hosted_file(wheels[0])['sha256'] == sha(wheel), 'Durable wheel copy differs')
        require(hosted_source(recipe) == initial, 'Build source drift')
        wheel_proof = hosted_wheel(wheel,package_version)
        venv = root / 'measurement-venv'
        run('VENV', [recipe['python'], '-m', 'venv', str(venv)], 120)
        measurement_python = str(venv / 'bin/python')
        run('INSTALL', [measurement_python, '-I', '-B', '-m', 'pip', '--isolated', '--disable-pip-version-check',
            'install', '--no-index', '--no-deps', str(wheel)], 180)
        wheel_proof.update({'actual_build': wheel_build, 'actual_source': hosted_file(out / 'SOURCE.json'),
                            'profile': profile, 'cargo_event': hosted_file(out / 'WHEEL-CARGO-EVENT.json')})
        atomic_json(out / 'WHEEL-PROOF.json', wheel_proof)
        admission = {'schema': 'f285-observed-same-job-build-v1', 'recipe': recipe, 'source': hosted_file(out / 'SOURCE.json'),
            'wheel': hosted_file(wheel), 'cli': hosted_file(cli), 'tools': hosted_file(out / 'TOOLS.json'),
            'setup': hosted_file(out / 'SETUP-ADMISSION.json'), 'version': package_version,
            'ordinary_cargo_environment': dict(env, cargo_path=recipe['cargo']),
            'wheel_cargo_event': hosted_file(out / 'WHEEL-CARGO-EVENT.json'), 'wheel_proof': hosted_file(out / 'WHEEL-PROOF.json'),
            'measurement_python': measurement_python,
            'install': hosted_file(out / 'INSTALL/RESULT.json'), 'install_request': hosted_read(hosted_file(out / 'INSTALL/REQUEST.json')),
            'build_requests': {'wheel': hosted_read(wheel_build['request']), 'cli': hosted_read(cli_build['request'])},
            'profile': profile, 'builds': {'wheel': hosted_file(out / 'WHEEL-BUILD/RESULT.json'), 'cli': hosted_file(out / 'CLI-BUILD/RESULT.json')},
            'interpreter_sha256': sha(measurement_python), 'independently_reviewed': False, 'physical_exclusivity_proved': False}
        atomic_json(out / 'ADMISSION.json', admission)
        for case in HOSTED_F285_ORDER:
            row = {'case': case, 'complete': False, 'failure': None}
            summary['workers'].append(row)
            pre = hosted_quiet(out, 'QUIET-' + case + '-BEFORE', controller_deadline)
            require(pre['passed'], 'Guest pre-case quiet predicate failed')
            destination = out / ('case-' + case)
            argv = [measurement_python, '-I', '-B', str(Path(__file__).resolve()), '--hosted-f285-case', case,
                '--hosted-admission', str(out / 'ADMISSION.json'), '--hosted-admission-sha256', sha(out / 'ADMISSION.json'), '--output', str(destination)]
            worker_tmp = root / 'tmp' / ('case-' + case)
            worker_tmp.mkdir()
            worker_label = 'WORKER-' + case
            owned = hosted_owned(worker_label, argv, source, dict(env, TMPDIR=str(worker_tmp)), out,
                                 hosted_budget(controller_deadline, 1800), monitored=True)
            row['owned'] = owned
            temporary = hosted_harvest_worker_tmp(worker_tmp, out / worker_label, owned['group_drained'],
                                                  min(controller_deadline, time.monotonic()+30))
            row['temporary'] = hosted_file(out / worker_label / 'AVAILABLE-WORKER-TMP.json')
            post = hosted_quiet(out, 'QUIET-' + case + '-AFTER', controller_deadline)
            require(post['passed'] and temporary['completed'] and owned['failure'] is None and not owned['capture_errors']
                    and owned['group_drained'] and owned['exit'] in (0, 1)
                    and owned['monitor']['complete'] and owned['monitor']['passed'], 'Hosted worker or guest accounting unqualified')
            report = hosted_read(hosted_file(destination / 'report.json'))
            require(report['complete'] and report['exit_code'] == owned['exit'], 'Hosted original workload recording incomplete')
            row.update({'complete': True, 'numeric_passed': owned['exit'] == 0, 'report': hosted_file(destination / 'report.json')})
            require(hosted_source(recipe) == initial and hosted_file(wheel) == admission['wheel'] and hosted_file(cli) == admission['cli'], 'Observed hosted source/artifacts drift')
        summary['complete'] = True
        summary['all_five_numeric_passed'] = all(w['numeric_passed'] for w in summary['workers'])
        exit_code = 0 if summary['all_five_numeric_passed'] else 1
    except BaseException as error:
        summary['failure'] = {'type': type(error).__name__, 'message': str(error)}
    finally:
        for sig in previous_handlers: signal.signal(sig, signal.SIG_IGN)
        try:
            if (out / 'artifacts').is_dir():
                summary['available_final_artifacts'] = hosted_harvest(root, out, 'FINAL')
        except BaseException as capture_error:
            summary['artifact_capture_failure'] = {'type': type(capture_error).__name__, 'message': str(capture_error)}
            exit_code = 2
        summary['controller_budget_seconds'] = 310 * 60
        summary['cleanup_reserve_seconds'] = 120
        summary['exit_code'] = exit_code
        try:
            atomic_json(out / 'HOSTED-RESULTS.json', summary)
        finally:
            for sig, handler in previous_handlers.items(): signal.signal(sig, handler)
    return exit_code


if __name__ == '__main__':
    if any(argument.startswith('--hosted-') for argument in sys.argv[1:]):
        sys.exit(hosted_main())
    sys.exit(main())
