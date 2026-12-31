from __future__ import annotations

import argparse
import contextlib
import copy
import fnmatch
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import tarfile
import tempfile
import textwrap
import tomllib
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from scripts import fetch_docx_corpus
from scripts import fetch_pptx_corpus
from scripts import readme_doctests
from scripts import install_pinned_libreoffice
from scripts import install_pinned_pandoc
from scripts import install_pinned_poppler
from scripts import sprint_workflow as workflow


# The finite F295 LOCAL roster. Catalogue timing selectors remain separate.
F295_LOCAL_NATIVE = {
    "rdocx": (
        "document::tests::body_lookup_work_is_linear_at_250_and_1000",
        "document::tests::staging_reads_only_the_main_part_blocks_an_edit_changes",
        "document::tests::fx237_table_cell_snapshots_scan_each_source_and_visit_each_cell_once",
        "document::tests::issue389_local_edits_do_not_scale_with_unrelated_package",
        "document::tests::issue437_direct_cell_edit_publishes_once_and_roundtrips",
        "document::tests::issue437_unqualified_cell_candidate_matches_checked_legacy_policy",
        "document::tests::issue437_styles_copy_on_write_and_same_bytes_replacement",
        "document::tests::fx211_selected_run_xml_replaces_checked_existing_owner_atomically",
        "document::tests::f295_f302_body_replacement_counts_real_paragraph_work",
        "document::tests::f295_whole_model_clone_counts_actual_typed_copies",
        "document::tests::f295_scalar_cell_preparation_observes_real_work",
        "document::tests::f295_real_registry_rescan_exceeds_existing_owner_budget",
        "document::tests::f295_word_part_parser_units_keep_real_failures",
    ),
    "rdocx-oxml": (
        "placeholder::tests::f295_f302_literal_miss_work_after_admission",
        "placeholder::tests::f295_f302_literal_forward_hit_payloads",
        "placeholder::tests::f295_f302_literal_fallback_keeps_old_work",
        "placeholder::tests::f295_f302_real_extra_map_exceeds_zero_map_allowance",
        "document::tests::f295_whole_writer_callee_units_are_not_site_markers",
    ),
    "rpptx": (
        "issue389_local_edits_do_not_scale_with_unrelated_package",
        "write_tests::commit_counters_follow_real_work",
        "write_tests::f295_presentation_clone_counts_real_callee_work",
        "write_tests::f295_complete_part_parser_units_keep_real_failures",
    ),
    "oxml-opc": (
        "package::tests::f295_package_clone_counts_real_callee_work",
        "package::tests::f295_package_work_counts_real_read_write_and_preflight_refusal",
        "package::tests::f295_metadata_parser_units_keep_real_failures",
    ),
}
F295_LOCAL_BINDING = {"rdocx-py": (
    "document::issue398_read_handles_visit_only_the_selected_owner_after_open",
    "document::fx237_revision_route_work_is_linear",
    "document::fx283_first_properties_relocate_held_paragraphs_and_text_retires_descendants",
    "document::fx283_empty_cell_birth_and_refused_commit_publish_atomically",
)}
F295_LOCAL_INSTALLED = (
    "test_issue403_shape_edits_do_the_same_inventory_work_at_n_and_4n_slides",
    "test_issue403_package_edits_do_the_same_commit_work_at_n_and_4n_slides",
)


def f295_validate_selected_outcomes(expected, actual):
    """Accept exact selected execution rows only, with real child and semantic success."""
    if len(expected) != len(set(expected)) or len(actual) != len(expected):
        raise ValueError("F295 selected membership is incomplete or duplicated")
    names = [row["name"] for row in actual]
    if len(names) != len(set(names)) or set(names) != set(expected):
        raise ValueError("F295 selected membership differs")
    for row in actual:
        if type(row.get("actual_exit")) is not int or row["actual_exit"] != 0 or row.get("skipped") or not row.get("one_pass_summary"):
            raise ValueError("F295 required member failed or skipped")
        for key in ("producer_exit", "producer_pid", "child_pid", "artifact_sha256", "source_sha256", "argv", "stdout_sha256", "stderr_sha256"):
            if key not in row or row[key] is None:
                raise ValueError("F295 missing actual producer/member custody")
        if type(row["producer_exit"]) is not int or row["producer_exit"] != 0 or any(type(row[key]) is not int or row[key] <= 0 for key in ("producer_pid", "child_pid")):
            raise ValueError("F295 invalid successful producer/member identity")
        for key in ("artifact_sha256", "source_sha256", "stdout_sha256", "stderr_sha256"):
            if not re.fullmatch(r"[0-9a-f]{64}", row[key]):
                raise ValueError("F295 invalid digest")
        if not isinstance(row["argv"], list) or not row["argv"]:
            raise ValueError("F295 missing actual argv")


def f295_workspace_outcomes(expected, text, custody):
    """Join real unfiltered workspace PASS outcomes to the selected Native roster."""
    outcomes = []
    for name in expected:
        matches = re.findall(r"^test " + re.escape(name) + r" \.\.\. (ok|FAILED|ignored[^\n]*)$", text, re.MULTILINE)
        if len(matches) != 1:
            raise ValueError("F295 workspace required member absent or duplicated")
        outcomes.append(dict(custody, name=name, skipped=matches[0].startswith("ignored"), one_pass_summary=matches[0] == "ok"))
    f295_validate_selected_outcomes(expected, outcomes)
    return outcomes


def f295_cargo_members(lane, workspace_argv=None):
    """Bind Native workspace outcomes and the separate embedded binding controls."""
    if lane not in ("native", "native-workspace", "binding"):
        raise ValueError("unknown F295 LOCAL producer")
    if "FX237_PROFILE_INPUT" in os.environ:
        raise ValueError("F295 count producer cannot select the optional clock branch")
    roster = F295_LOCAL_BINDING if lane == "binding" else F295_LOCAL_NATIVE
    root = workflow.REPO
    output = Path(os.environ["RUNNER_TEMP"]) / ("f295-" + lane)
    output.mkdir()
    rows = []
    source_files = subprocess.check_output(["git", "ls-files"], cwd=root, text=True).splitlines()
    source = {name: hashlib.sha256((root / name).read_bytes()).hexdigest() for name in source_files}
    source_digest = hashlib.sha256(json.dumps(source, sort_keys=True).encode()).hexdigest()
    def persist_rows():
        temporary = output / "RESULTS.next"
        temporary.write_text(json.dumps(rows, indent=2) + "\n")
        temporary.replace(output / "RESULTS.json")
    def child(name, argv):
        stdout, stderr = output / (name + ".stdout"), output / (name + ".stderr")
        row = {"name": name, "argv": argv, "stdout": str(stdout), "stderr": str(stderr)}
        with stdout.open("xb") as out, stderr.open("xb") as err:
            process = subprocess.Popen(argv, cwd=root, stdout=out, stderr=err, start_new_session=True)
            row["child_pid"] = process.pid
            try:
                process.wait()
            finally:
                if process.poll() is None:
                    import signal
                    try:
                        os.killpg(process.pid, signal.SIGTERM)
                    except ProcessLookupError:
                        pass
                    try:
                        process.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        try:
                            os.killpg(process.pid, signal.SIGKILL)
                        except ProcessLookupError:
                            pass
                        process.wait()
                row["actual_exit"] = process.returncode
                rows.append(row)
                # Actual wait/paths survive interruption before all enrichment.
                persist_rows()
        # The actual completed child is durable before hashes or postguards.
        row["stdout_sha256"] = hashlib.sha256(stdout.read_bytes()).hexdigest()
        row["stderr_sha256"] = hashlib.sha256(stderr.read_bytes()).hexdigest()
        persist_rows()
        if row["actual_exit"] != 0:
            raise RuntimeError("F295 child failed: " + name)
        if any(hashlib.sha256((root / name).read_bytes()).hexdigest() != digest for name, digest in source.items()):
            raise RuntimeError("F295 producer source changed")
        return row
    argv = ["cargo", "test", "--locked", "--all-features", "--lib", "--no-run", "--message-format=json"]
    # The binding producer deliberately has extension-module OFF.
    if lane == "binding":
        argv.remove("--all-features")
    for crate in roster:
        argv += ["-p", crate]
    if lane == "native-workspace":
        required = ["cargo", "test", "--workspace", "--all-features", "--exclude", "rdocx-py", "--exclude", "rpptx-py", "--message-format=json", "--", "--color", "never"]
        if workspace_argv != required:
            raise ValueError("F295 workspace execution changed or filtered")
        previous = output.parent / "f295-native"
        if json.loads((previous / "SOURCE.json").read_text()) != source:
            raise ValueError("F295 Native collection source changed before workspace")
        prior = json.loads((previous / "ARTIFACTS.json").read_text())
        if set(prior) != set(roster) or any(hashlib.sha256(Path(value["f295_retained"]["path"]).read_bytes()).hexdigest() != value["f295_retained"]["sha256"] for value in prior.values()):
            raise ValueError("F295 prior Native collection artifact changed")
        argv = required
    elif workspace_argv is not None:
        raise ValueError("unexpected F295 workspace arguments")
    build = child("workspace" if lane == "native-workspace" else "build", argv)
    artifacts = {}
    for line in Path(build["stdout"]).read_text().splitlines():
        if not line.startswith("{"):
            continue
        item = json.loads(line)
        if item.get("reason") != "compiler-artifact" or not item.get("executable") or not item["profile"]["test"]:
            continue
        crate = Path(item["manifest_path"]).parent.name
        if crate in roster and Path(item["target"]["src_path"]).resolve() == root / "crates" / crate / "src/lib.rs":
            if crate in artifacts or not item["profile"]["debug_assertions"] or "extension-module" in item["features"]:
                raise ValueError("F295 wrong or duplicate test producer")
            artifacts[crate] = item
    if set(artifacts) != set(roster):
        raise ValueError("F295 producer omitted a required crate")
    outcomes = []
    for crate, expected in roster.items():
        artifact = Path(artifacts[crate]["executable"])
        retained = output / (crate + "-libtest")
        retained.write_bytes(artifact.read_bytes())
        artifact_sha = hashlib.sha256(retained.read_bytes()).hexdigest()
        artifacts[crate]["f295_retained"] = {"path": str(retained), "sha256": artifact_sha}
        (output / "ARTIFACTS.json").write_text(json.dumps(artifacts, indent=2) + "\n")
        listed = child(crate + "-list", [str(artifact), "--list"])
        names = [line[:-6] for line in Path(listed["stdout"]).read_text().splitlines() if line.endswith(": test")]
        if any(names.count(name) != 1 for name in expected):
            raise ValueError("F295 exact test member absent or duplicated")
        if lane == "native-workspace":
            custody = dict(build, producer_exit=build["actual_exit"], producer_pid=build["child_pid"], artifact_sha256=artifact_sha, source_sha256=source_digest)
            outcomes.extend(f295_workspace_outcomes(expected, Path(build["stdout"]).read_text(), custody))
        if lane == "binding":
            for index, name in enumerate(expected):
                row = child(crate + "-case-" + str(index), [str(artifact), name, "--exact", "--nocapture"])
                text = Path(row["stdout"]).read_text()
                row = dict(row, name=name, producer_exit=build["actual_exit"], producer_pid=build["child_pid"], artifact_sha256=artifact_sha, source_sha256=source_digest, skipped="ignored" in text and "1 ignored" in text, one_pass_summary="1 passed; 0 failed; 0 ignored" in text)
                outcomes.append(row)
                f295_validate_selected_outcomes(expected[:index + 1], outcomes)
                if hashlib.sha256(artifact.read_bytes()).hexdigest() != artifact_sha:
                    raise ValueError("F295 executed artifact changed")
    if lane != "native":
        f295_validate_selected_outcomes([name for members in roster.values() for name in members], outcomes)
    (output / "SOURCE.json").write_text(json.dumps(source, indent=2) + "\n")
    (output / "ARTIFACTS.json").write_text(json.dumps(artifacts, indent=2) + "\n")
    (output / "OUTCOMES.json").write_text(json.dumps(outcomes, indent=2) + "\n")


def f295_installed_members(junit):
    """Inspect the already executed full-suite JUnit, without another product call."""
    import xml.etree.ElementTree as ET
    cases = ET.parse(junit).getroot().iter("testcase")
    selected = [case for case in cases if case.get("name") in F295_LOCAL_INSTALLED]
    if sorted(case.get("name") for case in selected) != sorted(F295_LOCAL_INSTALLED):
        raise ValueError("F295 installed selected member absent or duplicated")
    if any(case.find(tag) is not None for case in selected for tag in ("skipped", "failure", "error")):
        raise ValueError("F295 installed selected member did not pass")


def f295_validate_final_growth_members(expected, rows):
    """Require complete raw original membership without classifying a numeric pass."""
    names = [row["nodeid"] for row in rows]
    if len(names) != len(set(names)) or set(names) != set(expected):
        raise ValueError("F295 original final growth report is incomplete")
    for row in rows:
        if row.get("phase") != "call" or row.get("outcome") not in ("passed", "failed"):
            raise ValueError("F295 original final call outcome is missing or skipped")
        if not row.get("source_sha256") or not row.get("artifact_sha256"):
            raise ValueError("F295 original final source/artifact custody is missing")
    # Original numeric predicates, cohorts and classification remain authoritative.
    # A complete report can contain real failures and is not acceptance by itself.



def f295_catalogue_contract(family, text):
    """Validate tracked original recipe AST and exact ordered IDs without importing it."""
    import ast
    expected = {
        "word": (252, "6f1e691d772af9a79bde338d267ec6301f38467529b307d6a36a650c3d9892a4", "3d2331caae03dcb267a07405417f71b5b468b16f16c8cccf722032349cb16119"),
        "ppt": (248, "a0ce5063c5d11ed07fefe49a1f574f9729f82f66b9bed8e324341fd1804de49e", "09b7d8c6a5be5ee7378f9a8176a5d4da43b9deb23dbea57aa6e0f19d2b0d61bd"),
    }
    count, key_hash, recipe_hash = expected[family]
    begin = "# F295_" + family.upper() + "_CATALOGUE_BEGIN\n"
    end = "# F295_" + family.upper() + "_CATALOGUE_END\n"
    if text.count(begin) != 1 or text.count(end) != 1:
        raise ValueError("F295 catalogue source envelope is missing or duplicated")
    code = text.split(begin, 1)[1].split(end, 1)[0]
    tree = ast.parse(code)
    # Python 3.13 omits empty fields from ast.dump by default. show_empty keeps
    # the pinned 3.12 dump on every supported interpreter.
    dump_options = {"show_empty": True} if sys.version_info >= (3, 13) else {}
    dump = ast.dump(tree, include_attributes=False, **dump_options)
    if hashlib.sha256(dump.encode()).hexdigest() != recipe_hash:
        raise ValueError("F295 original recipe/helper/protocol AST changed")
    prefix = "_f295_" + family + "_"
    names = (prefix + "TIMED", prefix + "READS_TIMED")
    keys = []
    def literal_key(node, values):
        if isinstance(node, ast.Constant): return node.value
        if isinstance(node, ast.Name): return values[node.id]
        if isinstance(node, ast.JoinedStr):
            return "".join(str(literal_key(value.value, values)) if isinstance(value, ast.FormattedValue) else value.value for value in node.values)
        raise ValueError("unsupported F295 original key producer")
    for node in tree.body:
        if isinstance(node, ast.Assign) and isinstance(node.value, ast.Dict):
            if any(isinstance(target, ast.Name) and target.id in names for target in node.targets):
                keys.extend(ast.literal_eval(key) for key in node.value.keys)
        if isinstance(node, ast.For) and isinstance(node.target, ast.Name):
            for assignment in node.body:
                if isinstance(assignment, ast.Assign):
                    for target in assignment.targets:
                        if isinstance(target, ast.Subscript) and isinstance(target.value, ast.Name) and target.value.id == names[0]:
                            for value in ast.literal_eval(node.iter):
                                keys.append(literal_key(target.slice, {node.target.id: value}))
    if len(keys) != count or len(keys) != len(set(keys)) or hashlib.sha256(json.dumps(keys, separators=(",", ":"), ensure_ascii=False).encode()).hexdigest() != key_hash:
        raise ValueError("F295 original ordered catalogue IDs changed")
    for name in ("test_f295_original_" + family + "_scaling", "test_f295_original_" + family + "_surface_audit"):
        selected = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name == name]
        if len(selected) != 1 or not any(isinstance(tag, ast.Attribute) and tag.attr == "f295_final_growth" for tag in selected[0].decorator_list):
            raise ValueError("F295 final growth/audit selector changed")
    return keys


class SprintWorkflowTests(unittest.TestCase):

    def assert_semver_ci_signer_write_scope(self, ci):
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(ci,'permissions:'),2),('contents: read',))
        self.assertFalse(any('write-all' in line for line in self.operative_lines(ci)))
        job_section=self.yaml_block(ci,'jobs:')
        jobs=re.findall(r'^  ([a-z][a-z0-9-]*):$',job_section,re.MULTILINE)
        self.assertIn('semver-sign',jobs)
        for key in jobs:
            block=self.yaml_block(job_section,'  '+key+':')
            if key=='semver-sign':
                permissions=self.yaml_direct_lines(self.yaml_block(block,'    permissions:'),6)
                self.assertEqual(len(permissions),4)
                self.assertEqual(set(permissions),{'contents: read','actions: read','id-token: write','attestations: write'})
            else:
                self.assertFalse(any('id-token: write' in line or 'attestations: write' in line for line in self.operative_lines(block)),key)

    def test_semver_ci_permission_scope_refuses_write_outside_signer(self):
        ci=(workflow.REPO/'.github/workflows/ci.yml').read_text();self.assert_semver_ci_signer_write_scope(ci)
        for key in ('python-bindings','wasm','semver-linux'):
            block=self.yaml_block(ci,'  '+key+':');mutated=block.replace('    steps:','    permissions:\n      id-token: write\n    steps:',1)
            with self.subTest(key=key),self.assertRaises(AssertionError):self.assert_semver_ci_signer_write_scope(ci.replace(block,mutated,1))
        for permission in ('id-token: write','attestations: write'):
            mutated=ci.replace('      '+permission,'      '+permission.replace('write','none'),1)
            with self.subTest(permission=permission),self.assertRaises(AssertionError):self.assert_semver_ci_signer_write_scope(mutated)

    def test_semver_optional_reuse_acquisition_failure_retains_refusal_and_reacquires(self):
        for stage in ('collection','selection','download','origin'):
            with self.subTest(stage=stage),tempfile.TemporaryDirectory() as directory,contextlib.ExitStack() as stack:
                destination=Path(directory)/'optional';attempt={'target':'x86_64-unknown-linux-gnu','status':'success','active_current_producer':False,'artifact':{'id':1}}
                stack.enter_context(patch.object(workflow,'_semver_authority_location',return_value=('S96',None)))
                collector=stack.enter_context(patch.object(workflow,'_collect_release_semver_authority',side_effect=ValueError('synthetic inventory drift') if stage=='collection' else None,return_value=({'source_identity':'source'},{'attempts':[attempt]})))
                stack.enter_context(patch.object(workflow,'select_semver_attempt',side_effect=ValueError('synthetic incomparable attempts') if stage=='selection' else None,return_value=attempt))
                stack.enter_context(patch.object(workflow,'_semver_download_proof',side_effect=OSError('synthetic unavailable artifact') if stage=='download' else None,return_value=Path(directory)/'proof'))
                stack.enter_context(patch.object(workflow,'_semver_download_origin_proofs',side_effect=ValueError('synthetic origin missing') if stage=='origin' else None,return_value=[]))
                self.assertEqual(workflow._prepare_release_semver_reuse({'scope':'all'},'x86_64-unknown-linux-gnu',destination),[])
                record=workflow._semver_read(destination/'reuse-invalidation.json');self.assertIn('synthetic',record['error']);self.assertIn('reacquire',record['decision']);collector.assert_called_once()

    def test_semver_native_setup_accepts_canonical_rustup_proxy_without_byte_identity(self):
        target='x86_64-unknown-linux-gnu'
        for disposition in ('valid','wrong-current','wrong-pinned','wrong-bare',
                            'alias','alias-wrong-current','alias-wrong-pinned','alias-wrong-bare',
                            'alias-wrong-host','alias-wrong-override','alias-missing-manager',
                            'alias-copied-manager','alias-foreign-tool','direct'):
            with self.subTest(disposition=disposition),tempfile.TemporaryDirectory() as directory:
                root=Path(directory);rust=root/'sysroot/bin';cargo_home=root/'cargo-home';proxies=cargo_home/'bin';payload=root/'payload'
                for folder in (rust,proxies,payload):folder.mkdir(parents=True)
                for name in ('rustc','cargo','rustdoc'):
                    (rust/name).write_bytes(('actual qualified '+name).encode());(rust/name).chmod(0o700);(proxies/name).write_bytes(('independent proxy '+name).encode());(proxies/name).chmod(0o700)
                manager=proxies/'rustup';manager.write_bytes(b'canonical rustup distinct bytes');manager.chmod(0o700)
                env={'PATH':str(proxies),'CARGO_HOME':str(cargo_home)}
                if disposition.startswith('alias'):
                    backend=root/'backend/runtime-core';backend.parent.mkdir();backend.write_bytes(b'shared executable backend');backend.chmod(0o700)
                    for name in ('rustc','cargo','rustdoc'):
                        (proxies/name).unlink();(proxies/name).symlink_to(backend)
                    manager.unlink();external=root/'external';external.mkdir();manager=external/'rustup';manager.symlink_to(backend)
                    env['PATH']=str(proxies)+os.pathsep+str(external)
                    if disposition=='alias-copied-manager':
                        manager.unlink();manager.write_bytes(backend.read_bytes());manager.chmod(0o700)
                        self.assertEqual(workflow._semver_hash(manager),workflow._semver_hash(backend))
                        self.assertNotEqual(manager.resolve(),backend.resolve())
                    elif disposition=='alias-foreign-tool':
                        foreign=root/'foreign';foreign.mkdir();(foreign/'rustc').symlink_to(backend)
                        env['PATH']=str(foreign)+os.pathsep+env['PATH']
                    elif disposition=='alias-missing-manager':manager.unlink()
                    elif disposition=='alias-wrong-override':env['RUSTC']=str(root/'foreign-rustc')
                elif disposition=='direct':env['PATH']=str(rust)
                calls=[]
                def run(argv,cwd,env,destination,name,timeout=3600):
                    calls.append([str(a) for a in argv]);destination=Path(destination);destination.mkdir(exist_ok=True)
                    if name=='sysroot':text=str(rust.parent)+'\n'
                    elif name=='tool':text='cargo-semver-checks 0.51.0\n'
                    elif len(argv)>1 and argv[1]=='which':
                        self.assertEqual(str(argv[0]),str(manager),'invoke the lexical rustup alias, not its backend basename')
                        wrong=disposition.endswith('wrong-current') and '--toolchain' not in argv or disposition.endswith('wrong-pinned') and '--toolchain' in argv
                        text=str((root/'foreign' if wrong else rust)/argv[-1])+'\n'
                    else:
                        tool=Path(argv[0]).name;host='aarch64-apple-darwin' if disposition=='alias-wrong-host' else target
                        text=tool+' 1.97.1\n'+('host: '+host+'\n' if tool=='rustc' else '')
                        if disposition.endswith('wrong-bare') and name.startswith('inherited-'):text+='foreign actual proxy output\n'
                    (destination/(name+'.stdout')).write_text(text);(destination/(name+'.stderr')).write_text('')
                    return {'argv':[str(a) for a in argv],'exit':0,'timed_out':False,'launch_error':None}
                if disposition not in ('valid','alias','direct'):
                    with patch.object(workflow,'_semver_run',side_effect=run),self.assertRaises(ValueError):workflow._semver_native_setup('/unused-pinned-tool',target,payload,env)
                    inputs=workflow._semver_read(payload/'setup/tool-resolution-input.json');self.assertIn('sha256',inputs['inherited']['rustc'])
                    self.assertFalse((payload/'setup/inner-tools.json').exists())
                    continue
                with patch.object(workflow,'_semver_run',side_effect=run):observed=workflow._semver_native_setup('/unused-pinned-tool',target,payload,env)
                self.assertEqual(set(observed),{'rustc','cargo','rustdoc'})
                self.assertEqual(Path(workflow.shutil.which('cargo',path=env['PATH'])).resolve(),(rust/'cargo').resolve())
                inputs=workflow._semver_read(payload/'setup/tool-resolution-input.json');self.assertIn('sha256',inputs['inherited']['rustc'])
                if disposition=='direct':
                    self.assertFalse(any(len(argv)>1 and argv[1]=='which' for argv in calls))
                else:
                    self.assertEqual(sum('--toolchain' in argv and '1.97.1' in argv for argv in calls),3)
                    if disposition=='valid':self.assertNotEqual(workflow._semver_hash(proxies/'rustc'),workflow._semver_hash(manager))
                    else:
                        self.assertEqual(inputs['inherited']['rustc']['resolved_path'],inputs['inherited']['rustup']['resolved_path'])
                        self.assertEqual(sum(len(argv)>1 and argv[1]=='which' for argv in calls),6)
                        resolution=workflow._semver_read(payload/'setup/inner-tools.json')
                        self.assertTrue(all(row['manager_provenance']=='shared-proxy-backend' for row in resolution.values()))

    def test_semver_canary_fetch_qualifies_complete_cache_then_locked_offline_graph(self):
        for failure in (None,'fetch-failure','changed-lock'):
            with self.subTest(failure=failure),tempfile.TemporaryDirectory() as directory,contextlib.ExitStack() as stack:
                root=Path(directory).resolve();work=root/'client';work.mkdir();repository=root/'repository';source=repository/'crates/oxml-opc';source.mkdir(parents=True);rows=root/'row';rows.mkdir();fetched=False;calls=[]
                stack.enter_context(patch.object(workflow,'REPO',repository))
                common={'target':'x86_64-unknown-linux-gnu','rust':{name:{'path':'/'+name,'sha256':name,'version':name+' 1.97.1'} for name in ('cargo','rustc','rustdoc')},'scope':{'packages':{'oxml-opc':{'version':'0.15.0'}}},'shared_version':'0.15.0','env':{},'policy':'policy','source':{'sha256':'source'},'environment_identity':{'present_configs':{}}}
                stack.enter_context(patch.object(workflow,'_semver_external_work',return_value=work));stack.enter_context(patch.object(workflow,'_semver_configs',return_value={}))
                def run(argv,cwd,env,destination,name,timeout=3600):
                    nonlocal fetched
                    argv=[str(a) for a in argv];calls.append(argv);exit_code=0;text='';err='';cwd=Path(cwd)
                    if argv[1]=='check':
                        (work/'Cargo.lock').write_text('version=4\n');(work/'target').mkdir();artifact=work/'target/client.rmeta';artifact.write_bytes(b'synthetic new compiler artifact')
                        event={'reason':'compiler-artifact','package_id':'client','manifest_path':str(work/'Cargo.toml'),'target':{'name':'rdocx_semver_canary','kind':['lib'],'crate_types':['lib'],'src_path':str(work/'src/lib.rs')},'fresh':False,'profile':{'test':False},'filenames':[str(artifact)]};text=json.dumps(event)+'\n'+json.dumps({'reason':'build-finished','success':True})+'\n'
                    elif argv[1]=='fetch':
                        self.assertEqual(argv,['/cargo','fetch','--locked','--manifest-path',str(work/'Cargo.toml')]);self.assertEqual(cwd,work);fetched=True
                        if failure=='fetch-failure':exit_code=101;err='synthetic fetch failed'
                        if failure=='changed-lock':(work/'Cargo.lock').write_text('version=3\n')
                    elif argv[1]=='metadata':
                        if not fetched:raise ValueError('synthetic uncached all-platform dependency')
                        self.assertIn('--offline',argv);self.assertIn('--locked',argv)
                        metadata={'packages':[{'id':'client','name':'rdocx-semver-canary','version':'0.0.0','manifest_path':str(work/'Cargo.toml'),'source':None,'targets':[{'kind':['lib'],'name':'rdocx_semver_canary'}]},{'id':'opc','name':'oxml-opc','version':'0.15.0','manifest_path':str(source/'Cargo.toml'),'source':None} ]};text=json.dumps(metadata)
                    else:self.fail('unexpected synthetic command '+str(argv))
                    stdout=Path(destination)/(name+'.stdout');stderr=Path(destination)/(name+'.stderr');stdout.write_text(text);stderr.write_text(err);process={'argv':argv,'cwd':str(cwd),'exit':exit_code,'timed_out':False,'launch_error':None,'stdout_sha256':workflow._semver_hash(stdout),'stderr_sha256':workflow._semver_hash(stderr)};workflow._semver_write(Path(destination)/(name+'.process.json'),process);return process
                stack.enter_context(patch.object(workflow,'_semver_run',side_effect=run))
                if failure:
                    with self.assertRaises(ValueError):workflow._semver_canary_row('declared-arc','current-candidate',source,common,rows)
                    self.assertTrue((rows/'failed-retention.json').is_file());continue
                result=workflow._semver_canary_row('declared-arc','current-candidate',source,common,rows)
                self.assertEqual([argv[1] for argv in calls],['check','fetch','metadata'])
                self.assertEqual(workflow._semver_hash(workflow._semver_bound_file(rows,result['fetch']['lock_before'])),result['files']['lock']['sha256'])
                facts,key=workflow._semver_row_identity('canary','oxml-opc','0.15.0','current-candidate','default',common,{'canary':'declared-arc'})
                row={'key':key,'kind':'canary','input':facts,'status':'success','result':result};receipt={**common,'environment':{'configs':{}}}
                self.assertEqual(workflow._semver_validate_row(row,rows,receipt),row)
                broken=copy.deepcopy(row);broken['result']['fetch']['lock_before']['sha256']='0'*64
                with self.assertRaises(ValueError):workflow._semver_validate_row(broken,rows,receipt)
                # Retained hashes remain valid while the claimed command/lock role is wrong.
                process=workflow._semver_read(workflow._semver_bound_file(rows,result['fetch']['process']));process['argv']+=['--target',common['target']]
                workflow._semver_write(rows/'targeted-fetch.process.json',process)
                broken=copy.deepcopy(row);broken['result']['fetch']['process']=workflow._semver_existing_ref(rows,'targeted-fetch.process.json')
                with self.assertRaisesRegex(ValueError,'command/context'):workflow._semver_validate_row(broken,rows,receipt)
                broken=copy.deepcopy(row);broken['result']['fetch']['lock_before']['producer_path']=str(source/'Cargo.lock')
                with self.assertRaisesRegex(ValueError,'source role'):workflow._semver_validate_row(broken,rows,receipt)

    def test_semver_collector_setup_failure_invalidates_prior_real_complete_context(self):
        for failed in ('mkdtemp','raw-directory'):
            with self.subTest(failed=failed),self._semver_owned_authority_fixture() as fixture:
                workflow._collect_release_semver_authority('S96',fixture['scope'])
                self.assertEqual(workflow._load_release_semver_authority('S96',fixture['scope'])[0]['status'],'complete')
                error=OSError('synthetic acquisition setup failure')
                real_mkdir=Path.mkdir
                def mkdir(path,*args,**kwargs):
                    if path.name=='raw':raise error
                    return real_mkdir(path,*args,**kwargs)
                failure=patch.object(workflow.tempfile,'mkdtemp',side_effect=error) if failed=='mkdtemp' else patch.object(Path,'mkdir',mkdir)
                with failure,self.assertRaises(OSError) as raised:workflow._collect_release_semver_authority('S96',fixture['scope'])
                self.assertIs(raised.exception,error)
                self.assertEqual(workflow.load('S96')['semver_authority']['status'],'incomplete')
                with self.assertRaisesRegex(ValueError,'absent/incomplete'):workflow._load_release_semver_authority('S96',fixture['scope'])
                self._assert_semver_preserved_prior_state(fixture)

    def test_semver_process_retains_actual_exit_raw_bytes_and_timeout(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory)
            row=workflow._semver_run([sys.executable,'-B','-c','import sys; print("observed"); print("diagnostic",file=sys.stderr); sys.exit(7)'],root,dict(os.environ),root/'failed','child',10)
            self.assertEqual(row['exit'],7);self.assertFalse(row['timed_out']);self.assertIsNone(row['launch_error'])
            self.assertEqual((root/'failed/child.stdout').read_bytes(),b'observed\n')
            self.assertEqual(row['stderr_sha256'],workflow._semver_hash(root/'failed/child.stderr'))
            self.assertTrue(row['started'].endswith('Z'));self.assertTrue(row['completed'].endswith('Z'))
            with self.assertRaises(ValueError):workflow._semver_success(row)
            timed=workflow._semver_run([sys.executable,'-B','-c','import time; time.sleep(10)'],root,dict(os.environ),root/'timed','child',0.03)
            self.assertTrue(timed['timed_out']);self.assertNotEqual(timed['exit'],0)
            self.assertEqual(workflow._semver_read(root/'timed/child.process.json'),timed)

    def test_semver_empty_line_scope_still_refuses_current_suppression(self):
        scope=workflow._semver_scope('all')
        self.assertEqual(len(scope['packages']),22)
        query=next(iter(workflow.SEMVER_QUERY_POLICY))
        for owner in ('package','workspace'):
            package={};workspace={};table=package if owner=='package' else workspace
            table['metadata']={'cargo-semver-checks':{'lints':{query:'allow'}}}
            with self.subTest(owner=owner),self.assertRaisesRegex(ValueError,'override forbidden'):
                workflow.check_no_semver_overrides(package,workspace,workflow.SEMVER_QUERY_POLICY,role='current')
        real_read=Path.read_text
        def changed(path,*args,**kwargs):
            text=real_read(path,*args,**kwargs)
            if path==workflow.REPO/'crates/oxml-opc/Cargo.toml':text+='\n[package.metadata.cargo-semver-checks.lints]\n'+query+'="allow"\n'
            return text
        with patch.object(Path,'read_text',changed),self.assertRaisesRegex(ValueError,'override forbidden'):
            workflow._semver_scope('all')

    def test_semver_positive_canary_preserves_native_and_portable_artifact_roles(self):
        for target in (None,'x86_64-unknown-linux-gnu','x86_64-pc-windows-msvc'):
            with self.subTest(target=target),tempfile.TemporaryDirectory() as directory:
                physical=Path(directory);(physical/'src').mkdir();(physical/'target').mkdir()
                (physical/'src/lib.rs').write_bytes(workflow.SEMVER_CANARY_SOURCES['declared-arc']);(physical/'Cargo.toml').write_text('[package]\nname="client"\nversion="0.0.0"\n');(physical/'target/client.rmeta').write_bytes(b'synthetic real retained bytes')
                if target is None:root=physical
                else:root=workflow._semver_path('C:/native/client' if target.endswith('msvc') else '/native/client',target)
                source=root/'src/lib.rs';manifest=root/'Cargo.toml';artifact=root/'target/client.rmeta'
                client={'root':str(root),'source_sha256':hashlib.sha256(workflow.SEMVER_CANARY_SOURCES['declared-arc']).hexdigest(),'package_id':'client','target_name':'client','artifact_root':str(root/'target'),'subject':'current-candidate','expected':'compile-pass'}
                event={'reason':'compiler-artifact','package_id':'client','manifest_path':str(manifest),'target':{'name':'client','kind':['lib'],'crate_types':['lib'],'src_path':str(source)},'fresh':False,'profile':{'test':False},'filenames':[str(artifact)]}
                raw=(json.dumps(event)+'\n'+json.dumps({'reason':'build-finished','success':True})+'\n').encode()
                process={'cwd':str(root),'exit':0,'timed_out':False,'launch_error':None}
                kwargs={} if target is None else {'producer_target':target,'retained':{source:physical/'src/lib.rs',manifest:physical/'Cargo.toml',artifact:physical/'target/client.rmeta'}}
                result=workflow.release_semver_canary_diagnostics('declared-arc',client,raw,process,**kwargs)
                self.assertEqual(result['outcome'],'compile-pass');self.assertEqual(result['artifacts'][0][0]['sha256'],workflow._semver_hash(physical/'target/client.rmeta'))
                event['fresh']=True;bad=(json.dumps(event)+'\n'+json.dumps({'reason':'build-finished','success':True})+'\n').encode()
                with self.assertRaises(ValueError):workflow.release_semver_canary_diagnostics('declared-arc',client,bad,process,**kwargs)

    def test_semver_generated_side_valid_hash_role_swaps_are_refused_on_both_path_platforms(self):
        for target,prefix in [('x86_64-unknown-linux-gnu','/producer'),('x86_64-pc-windows-msvc','C:/producer')]:
            with self.subTest(target=target),tempfile.TemporaryDirectory() as directory:
                root=Path(directory);project=prefix+'/generated';source=prefix+'/source';library='oxml_opc';json_path=project+'/target/'+target+'/doc/'+library+'.json'
                def kept(name,data,producer):
                    (root/name).write_bytes(data)
                    return {'path':name,'producer_path':producer,'bytes':len(data),'sha256':hashlib.sha256(data).hexdigest()}
                manifest=('[package]\nname="placeholder"\n[workspace]\n[dependencies]\noxml-opc={path='+json.dumps(source)+'}\n').encode()
                refs={'manifest':kept('manifest',manifest,project+'/Cargo.toml'),'lock':kept('lock',b'[[package]]\nname="oxml-opc"\nversion="0.15.0"\n',project+'/Cargo.lock'),'lib':kept('lib',b'pub use oxml_opc::*;',project+'/lib.rs')}
                document={'crate_version':'0.15.0','index':{'0':{'name':library}},'root':0,'format_version':55}
                refs['json']=kept('doc',json.dumps(document).encode(),json_path)
                metadata={'target_directory':project+'/target','packages':[{'id':'subject','name':'oxml-opc','version':'0.15.0','source':None,'manifest_path':source+'/Cargo.toml','targets':[{'name':library,'kind':['lib']}],'features':{}}],'resolve':{'nodes':[{'id':'subject','features':[]}]}}
                refs['metadata']=kept('metadata',json.dumps(metadata).encode(),prefix+'/metadata.stdout')
                process={'exit':0,'timed_out':False,'launch_error':None,'cwd':prefix,'argv':['cargo','metadata','--locked','--offline','--manifest-path',project+'/Cargo.toml'],'stdout_sha256':refs['metadata']['sha256']}
                refs['metadata_process']=kept('process',json.dumps(process).encode(),prefix+'/metadata.process.json')
                side={**refs,'generation_before':None,'generation_after':{'sha256':refs['manifest']['sha256']},'source_root':source,'project':project,'configuration_cwd':prefix,'target':project+'/target','subject_package_id':'subject','library':library,'effective_features':[],'requested_features':[],'available_features':[],'json_path':json_path,'json_format':55}
                self.assertEqual(workflow._semver_validate_side(root,side,'oxml-opc','0.15.0',target,'default',prefix),side)
                for role in ('manifest','lock','lib','json'):
                    broken=copy.deepcopy(side);broken[role]['producer_path']=prefix+'/another-source/'+role
                    with self.subTest(role=role),self.assertRaisesRegex(ValueError,'role join'):
                        workflow._semver_validate_side(root,broken,'oxml-opc','0.15.0',target,'default',prefix)

    def test_semver_newer_owner_dispatch_does_not_poison_earlier_normal_catalog(self):
        with self._semver_owned_authority_fixture(owner=True) as fixture:
            actual=workflow._semver_api.side_effect
            def api(endpoint,destination,sequence,**kwargs):
                rewritten=endpoint.replace('/runs/100/','/runs/101/')
                pages,observation=actual(rewritten,destination,sequence,**kwargs)
                payload=pages[0]
                if endpoint.endswith('/runs?per_page=100'):
                    earlier=copy.deepcopy(payload['workflow_runs'][0]);earlier['id']=100
                    payload['workflow_runs'].append(earlier);payload['total_count']=2
                elif '/runs/100/' in endpoint:
                    if 'jobs?' in endpoint:
                        payload['jobs']=[j for j in payload['jobs'] if j['name']!='Owner unchanged compatibility corpus'];payload['total_count']=len(payload['jobs'])
                    elif 'artifacts?' in endpoint:
                        for artifact in payload['artifacts']:artifact['name']=artifact['name'].replace('-101-1','-100-1')
                    else:payload['id']=100
                raw=Path(destination)/observation['synthetic_file'];raw.unlink();workflow._semver_write(raw,payload)
                return [payload],observation
            with patch.object(workflow,'_semver_api',side_effect=api):
                _,catalog=workflow._collect_release_semver_authority('S96',fixture['scope'])
            self.assertEqual([a['run_id'] for a in catalog['excluded_owner_attempts']],[101])
            self.assertEqual({a['run_id'] for a in catalog['attempts']},{'100'})
            self.assertEqual({a['status'] for a in catalog['attempts']},{'success'})

    def _semver_attestation_fixture(self):
        expected={'packet_sha256':'a'*64,'bundle_sha256':'b'*64,'source_digest':'c'*40,'signer_digest':'d'*40,'build_config_digest':'e'*40,
                  'source_ref':'refs/heads/sprint/s96','signer_ref':'refs/heads/reviewed-builder','run_id':1234,'run_attempt':2,
                  'signer_workflow':'.github/workflows/ci.yml','source_workflow':'.github/workflows/ci.yml','event_name':'push','packet_subject_name':'native-semver.tar'}
        repo='https://github.com/tensorbee/rdocx'
        signer=repo+'/'+expected['signer_workflow']+'@'+expected['signer_ref']
        invocation=repo+'/actions/runs/1234/attempts/2'
        cert={'issuer':'https://token.actions.githubusercontent.com','subjectAlternativeName':signer,'buildSignerURI':signer,'buildSignerDigest':'d'*40,
              'runnerEnvironment':'github-hosted','sourceRepositoryURI':repo,'sourceRepositoryDigest':'c'*40,'sourceRepositoryRef':expected['source_ref'],
              'sourceRepositoryIdentifier':'1164240333','sourceRepositoryOwnerURI':'https://github.com/tensorbee','sourceRepositoryOwnerIdentifier':'263075749',
              'buildConfigURI':repo+'/'+expected['source_workflow']+'@'+expected['source_ref'],'buildConfigDigest':'e'*40,'buildTrigger':'push','runInvocationURI':invocation}
        predicate={'buildDefinition':{'buildType':'https://actions.github.io/buildtypes/workflow/v1','externalParameters':{'workflow':{'ref':expected['source_ref'],'repository':repo,'path':expected['source_workflow']}},
                   'internalParameters':{'github':{'event_name':'push','repository_id':'1164240333','repository_owner_id':'263075749','runner_environment':'github-hosted'}},
                   'resolvedDependencies':[{'uri':'git+'+repo+'@'+expected['source_ref'],'digest':{'gitCommit':'c'*40}}]},
                   'runDetails':{'builder':{'id':signer},'metadata':{'invocationId':invocation}}}
        verified={'mediaType':'application/vnd.dev.sigstore.verificationresult+json;version=0.1','signature':{'certificate':cert},
                  'verifiedTimestamps':[{'type':'TimestampAuthority','uri':'https://timestamp.github.example','timestamp':'2025-01-02T03:04:05.123456789Z'}],
                  'statement':{'_type':'https://in-toto.io/Statement/v1','subject':[{'name':'native-semver.tar','digest':{'sha256':'a'*64}}], 'predicateType':'https://slsa.dev/provenance/v1','predicate':predicate}}
        data=[{'attestation':{'bundle':{'synthetic':'fixture only, not signed'}},'verificationResult':verified}]
        process={'exit':0,'timed_out':False,'launch_error':None,'executable':'/trusted/gh','executable_sha256':workflow.SEMVER_GH_VERIFY_TOOLS['x86_64-unknown-linux-gnu']['executable_sha256'],'trusted_root_sha256':workflow.SEMVER_TRUSTED_ROOT_SHA256,
                 'packet_sha256':'a'*64,'bundle_sha256':'b'*64,'packet_path':'/owned/packet.tar','bundle_path':'/owned/bundle.json','trusted_root_path':'/owned/root.jsonl'}
        process['argv']=[process['executable'],'attestation','verify',process['packet_path'],'-R','tensorbee/rdocx','--bundle',process['bundle_path'],'--custom-trusted-root',process['trusted_root_path'],
                         '--signer-workflow','tensorbee/rdocx/'+expected['signer_workflow'],'--signer-digest',expected['signer_digest'],'--source-digest',expected['source_digest'],'--source-ref',expected['source_ref'],
                         '--cert-oidc-issuer','https://token.actions.githubusercontent.com','--deny-self-hosted-runners','--hostname','github.com','--format','json']
        process.update(verifier_implementation='gh',verifier_version='2.97.0',consumer_host='x86_64-unknown-linux-gnu')
        return data,process,expected

    def test_semver_verifier_output_requires_certificate_context_and_independent_process(self):
        def check(data,process,expected):
            raw=json.dumps(data,separators=(',',':')).encode();process={**process,'stdout_sha256':hashlib.sha256(raw).hexdigest()}
            policy={'implementation':'gh','version':'2.97.0','consumer_host':'x86_64-unknown-linux-gnu','executable_sha256':workflow.SEMVER_GH_VERIFY_TOOLS['x86_64-unknown-linux-gnu']['executable_sha256']}
            return workflow.qualify_semver_attestation(raw,process,expected,verifier_policy=policy)
        data,process,expected=self._semver_attestation_fixture()
        self.assertTrue(check(data,process,expected)['certificate_binding_qualified'])
        foreign=copy.deepcopy(data[0]);foreign['verificationResult']['signature']['certificate']['runInvocationURI']='foreign'
        data.insert(0,foreign);self.assertEqual(check(data,process,expected)['matching_result_index'],1)
        data.append(copy.deepcopy(data[1]))
        with self.assertRaisesRegex(ValueError,'exactly one'):check(data,process,expected)
        fields=self._semver_attestation_fixture()[0][0]['verificationResult']['signature']['certificate']
        for field in fields:
            for missing in (True,False):
                with self.subTest(certificate=field,missing=missing):
                    data,process,expected=self._semver_attestation_fixture();cert=data[0]['verificationResult']['signature']['certificate']
                    if missing:cert.pop(field)
                    else:cert[field]='foreign'
                    with self.assertRaises(ValueError):check(data,process,expected)
        for key,value in [('exit',1),('timed_out',True),('launch_error','failed'),('executable_sha256','0'*64),('trusted_root_sha256','0'*64),('packet_sha256','0'*64),('bundle_sha256','0'*64)]:
            with self.subTest(process=key):
                data,process,expected=self._semver_attestation_fixture();process[key]=value
                with self.assertRaises(ValueError):check(data,process,expected)
        for key in ('name','digest'):
            data,process,expected=self._semver_attestation_fixture();subject=data[0]['verificationResult']['statement']['subject'][0]
            subject[key]='foreign' if key=='name' else {'sha256':'0'*64}
            with self.assertRaises(ValueError):check(data,process,expected)
        data,process,expected=self._semver_attestation_fixture();data[0]['verificationResult'].pop('signature')
        with self.assertRaises(ValueError):check(data,process,expected)

    def test_semver_api_requests_are_paced_through_redirects_and_failures(self):
        clock = [0.0]
        requests = []
        api = 'https://crates.io/api/v1/crates/'
        routes = {
            api+'first/versions': (302, api+'second/versions'),
            'https://example.org/redirect': (302, api+'third/versions'),
            api+'blocked/versions': (403, None),
        }

        class Transport(workflow.urllib.request.HTTPSHandler):
            def https_open(self, request):
                from urllib.response import addinfourl
                requests.append((request.full_url, clock[0]))
                code, location = routes.get(request.full_url, (200, None))
                headers = {'location': location} if location else {}
                response = addinfourl(io.BytesIO(b'{}'), headers, request.full_url, code)
                response.msg = 'synthetic response'
                return response

        build = workflow.urllib.request.build_opener
        with tempfile.TemporaryDirectory() as directory, \
                patch.object(workflow.urllib.request, 'build_opener',
                             side_effect=lambda *handlers: build(*handlers, Transport())), \
                patch.object(workflow.time, 'sleep', side_effect=lambda seconds: clock.__setitem__(0, clock[0]+seconds)):
            root = Path(directory)
            workflow._semver_http(api+'first/versions', root/'first.json')
            workflow._semver_http('https://example.org/redirect', root/'redirect.json')
            with self.assertRaisesRegex(ValueError, 'failed/incomplete'):
                workflow._semver_http(api+'blocked/versions', root/'blocked.json')
            self.assertEqual(json.loads((root/'blocked.json.http.json').read_text())['status'], 403)
            self.assertEqual((root/'blocked.json').read_bytes(), b'{}')
            workflow._semver_http(api+'last/versions', root/'last.json')
            before = clock[0]
            workflow._semver_http('https://static.crates.io/crates/demo/demo.crate', root/'static')
            workflow._semver_http('https://pypi.org/pypi/rdocx/json', root/'pypi')
            self.assertEqual(clock[0], before)
        starts = [at for url, at in requests if url.startswith(api)]
        self.assertEqual(len(starts), 5)
        self.assertTrue(all(b-a >= 1 for a, b in zip(starts, starts[1:])), requests)

    def test_semver_native_registry_callers_are_serial_without_skipping_failed_successors(self):
        text = (workflow.REPO/'.github/workflows/ci.yml').read_text()
        def check(source):
            for successor, predecessor in [('semver-macos', 'semver-linux'),
                                            ('semver-windows', 'semver-macos')]:
                block = self.yaml_block(source, '  '+successor+':')
                self.assertIn('needs: '+predecessor, block)
                self.assertRegex(block, r'if: always\(\) && github.repository')
        check(text)
        for old, new in [('needs: semver-linux', 'needs: changes'),
                         ('needs: semver-macos', 'needs: changes'),
                         ('if: always() && github.repository', 'if: github.repository')]:
            with self.subTest(mutation=old), self.assertRaises(AssertionError):
                check(text.replace(old, new))

    def test_semver_archive_authenticates_before_extraction_and_preserves_failed_bytes(self):
        import gzip
        def package(name='demo-1.2.3/Cargo.toml',kind=tarfile.REGTYPE):
            stream=io.BytesIO()
            with tarfile.open(fileobj=stream,mode='w:') as archive:
                payload=b'[package]\nname="demo"\nversion="1.2.3"\n'
                member=tarfile.TarInfo(name);member.type=kind;member.size=len(payload) if kind==tarfile.REGTYPE else 0;member.linkname='outside'
                archive.addfile(member,io.BytesIO(payload) if member.size else None)
            return gzip.compress(stream.getvalue())
        class Response(io.BytesIO):
            status=200
            def geturl(self):return 'https://static.crates.io/crates/demo/demo-1.2.3.crate'
        for case,raw,checksum_error in [('valid',package(),False),('checksum',package(),True),('traversal',package('../escape'),False),('symlink',package(kind=tarfile.SYMTYPE),False),('duplicate',None,False)]:
            if raw is None:
                stream=io.BytesIO()
                with tarfile.open(fileobj=stream,mode='w:') as archive:
                    for _ in range(2):
                        content=b'[package]\nname="demo"\nversion="1.2.3"\n';member=tarfile.TarInfo('demo-1.2.3/Cargo.toml');member.size=len(content);archive.addfile(member,io.BytesIO(content))
                raw=gzip.compress(stream.getvalue())
            with self.subTest(case=case),tempfile.TemporaryDirectory() as directory:
                work=Path(directory);foreign=work/'foreign';foreign.write_bytes(b'preserve')
                opener=type('Opener',(),{'open':lambda self,*args,**kwargs:Response(raw)})()
                with patch.object(workflow.urllib.request,'build_opener',return_value=opener):
                    checksum='0'*64 if checksum_error else hashlib.sha256(raw).hexdigest()
                    if case=='valid':
                        source=workflow.release_semver_archive('demo','1.2.3',checksum,work)
                        self.assertEqual(tomllib.loads((source/'Cargo.toml').read_text())['package']['name'],'demo')
                    else:
                        with self.assertRaises(ValueError):workflow.release_semver_archive('demo','1.2.3',checksum,work)
                        self.assertEqual((work/'demo-1.2.3.crate').read_bytes(),raw)
                        self.assertEqual(workflow._semver_read(work/'demo-1.2.3.acquisition.json')['status'],'INCOMPLETE')
                        self.assertFalse((work/'demo-1.2.3').exists())
                self.assertEqual(foreign.read_bytes(),b'preserve')

    def _semver_protocol_fixture(self, old='0.14.3', new='0.14.4'):
        migration=old.split('.')[1]!=new.split('.')[1]
        phrase='major change' if migration else 'no change; assume minor' if old==new else 'minor change'
        ids=[] if migration else [q for q,(kind,level) in workflow.SEMVER_QUERY_POLICY.items() if kind=='major' and level!='allow']
        lines=[f'Checking oxml-opc v{old} -> v{new} ({phrase})',f'Starting {len(ids)} checks, {260-len(ids)} unnecessary']
        lines += ['Checking dependency v1.0.0','Finished dev [unoptimized + debuginfo] target(s) in 0.10s']
        lines += [f'PASS [   0.001s] major {q}' for q in ids]
        lines += [f'Checked [   0.020s] {len(ids)} checks: {len(ids)} pass, {260-len(ids)} skip','Summary no semver update required','Finished [   1.000s] oxml-opc']
        return '\n'.join(lines)+'\n'

    def test_semver_pinned_query_protocol_rejects_incomplete_and_foreign_results(self):
        parse=workflow.parse_semver_query_protocol
        for old,new in [('0.14.3','0.14.4'),('0.14.4','0.14.4'),('0.14.4','0.15.0')]:
            raw=self._semver_protocol_fixture(old,new)
            got=parse('oxml-opc',old,new,workflow.SEMVER_QUERY_POLICY,raw,'',0)
            self.assertTrue(got['protocol_complete']);self.assertEqual(len(got['nested_cargo_statuses']),2)
            self.assertEqual(got['clean_query_results'],new!='0.15.0')
            for changed in (raw.replace('Starting','Missing'),raw.replace('Summary','Missing'),raw.replace('Checking oxml-opc','Checking foreign'),raw+'Finished [   1.000s] oxml-opc\n',raw[:-1]):
                with self.subTest(old=old,new=new),self.assertRaises(ValueError):parse('oxml-opc',old,new,workflow.SEMVER_QUERY_POLICY,changed,'',0)
            for code in (1,100,101):
                with self.subTest(code=code),self.assertRaises(ValueError):parse('oxml-opc',old,new,workflow.SEMVER_QUERY_POLICY,raw,'',code)
        raw=self._semver_protocol_fixture();line=next(line for line in raw.splitlines() if line.startswith('PASS'))
        for changed in (raw.replace(line,line+'\n'+line),raw.replace(line,line.replace(line.split()[-1],'foreign_query')),raw.replace(line,'')):
            with self.assertRaises(ValueError):parse('oxml-opc','0.14.3','0.14.4',workflow.SEMVER_QUERY_POLICY,changed,'',0)

    def test_semver_execute_real_packet_empty_line_and_reused_api_archive_acquisition(self):
        for has_baseline,reuse,failed in ((False,False,False),(True,True,False),(False,False,True)):
            with self.subTest(baseline=has_baseline,reuse=reuse,failed=failed),tempfile.TemporaryDirectory() as directory,contextlib.ExitStack() as stack:
                root=Path(directory);repo=root/'repo';(repo/'crates/rpptx').mkdir(parents=True)
                (repo/'crates/rpptx/Cargo.toml').write_text('[package]\nversion="0.15.0"\n')
                output=root/'output';external=root/'external';external.mkdir()
                scope={'scope':'all','families':{'rdocx':{},'rpptx':{}},'packages':{'oxml-opc':{'version':'0.15.0'},'rdocx':{'version':'0.17.0'}}}
                environment={'configs':{},'flags':{}};source={'sha256':'source','files':{}}
                rust={name:{'path':'/'+name,'sha256':name,'version':name+' 1.97.1'} for name in ('cargo','rustc','rustdoc')}
                tool={'executable':'/tool'};target='x86_64-unknown-linux-gnu'
                stack.enter_context(patch.object(workflow,'REPO',repo));stack.enter_context(patch.object(workflow,'git_head',return_value='head'))
                stack.enter_context(patch.object(workflow,'_semver_host',return_value=target));stack.enter_context(patch.object(workflow,'_semver_tool_identity',return_value=tool))
                stack.enter_context(patch.object(workflow,'_semver_environment',return_value=({},environment)));stack.enter_context(patch.object(workflow,'_semver_source',return_value=source));stack.enter_context(patch.object(workflow,'_semver_policy',return_value='policy'))
                stack.enter_context(patch.object(workflow,'_semver_external_work',return_value=external));stack.enter_context(patch.object(workflow,'_semver_native_setup',return_value=rust));stack.enter_context(patch.object(workflow,'_semver_metadata',return_value={'packages':[]}))
                stack.enter_context(patch.object(workflow,'select_semver_members',return_value=[{'name':'oxml-opc','version':'0.15.0','api':'library'}]))
                selected=[{'num':'0.15.0','checksum':'c'*64}] if has_baseline else []
                stack.enter_context(patch.object(workflow,'_semver_registry',return_value={'oxml-opc':{'baselines':selected,'applicability':'compatible-baselines' if selected else 'empty-compatible-line'}}))
                historical={'meta':{'total':2,'next_page':None},'versions':[{'id':i+1,'crate':'oxml-opc','num':v,'yanked':False,'checksum':str(i+1)*64,'dl_path':'/api/v1/crates/oxml-opc/'+v+'/download'} for i,v in enumerate(('0.14.3','0.14.4'))]}
                def http(url,path):workflow._semver_write(path,historical)
                stack.enter_context(patch.object(workflow,'_semver_http',side_effect=http))
                acquired=[]
                def archive(crate,version,checksum,work):
                    acquired.append(version);bundle=work/(crate+'-'+version);source_root=bundle/'source'/(crate+'-'+version);source_root.mkdir(parents=True)
                    (source_root/'Cargo.toml').write_text('[package]\nname="'+crate+'"\nversion="'+version+'"\n');(work/(crate+'-'+version+'.crate')).write_bytes(b'synthetic compressed fixture')
                    return source_root
                stack.enter_context(patch.object(workflow,'release_semver_archive',side_effect=archive))
                reused_root=root/'prior';(reused_root/'payload').mkdir(parents=True)
                common={'target':target,'tool':tool,'rust':rust,'environment_identity':{'flags':{},'present_configs':{}},'source':source,'policy':'policy'}
                refs={}
                for view in ('default','all'):
                    facts,key=workflow._semver_row_identity('api','oxml-opc','0.15.0','0.15.0',view,common,{'archive_sha256':'c'*64})
                    refs[key]={'packet':{'owned_parent':reused_root},'facts':facts}
                stack.enter_context(patch.object(workflow,'_semver_execute_reuse',return_value=refs))
                def copied(reference,destination,facts):return {'key':workflow._semver_identity(facts),'kind':'api','input':facts,'status':'success','result':{'synthetic_reused':True}}
                copier=stack.enter_context(patch.object(workflow,'_semver_copy_reused_row',side_effect=copied))
                api=stack.enter_context(patch.object(workflow,'_semver_api_row',side_effect=AssertionError('reused/empty line must not execute API')))
                def canary(*args):
                    if failed:raise ValueError('synthetic compiler setup failure')
                    return {'synthetic_compiler_only':True}
                compiler=stack.enter_context(patch.object(workflow,'_semver_canary_row',side_effect=canary))
                args=argparse.Namespace(target=[target],tool=['/tool'],output=[str(output)])
                with contextlib.redirect_stdout(io.StringIO()):code=workflow._execute_release_semver(args,scope,{'directories':[root/'reuse'] if reuse else []})
                receipt=workflow._semver_read(output/'receipt.json')
                self.assertEqual(code,int(failed));self.assertEqual(receipt['complete'],not failed)
                self.assertEqual(compiler.call_count,7);self.assertEqual(copier.call_count,2 if reuse else 0);api.assert_not_called()
                self.assertEqual(set(acquired),{'0.14.3','0.14.4'}|({'0.15.0'} if has_baseline else set()))
                if reuse:self.assertTrue((output/'payload/archives/oxml-opc-0.15.0/published.crate').is_file())
                self.assertTrue((output/('semver-'+target+'.tar')).is_file());self.assertFalse(external.exists())
                unpack=workflow._semver_unpack_packet(output/('semver-'+target+'.tar'),root/'unpacked')
                self.assertEqual(unpack,receipt)

    def test_semver_ci_gate_requires_actual_admitted_union_and_preserves_skips(self):
        ci=(workflow.REPO/'.github/workflows/ci.yml').read_text()
        gate=self.yaml_block(ci,'  ci-gate:');script=self.yaml_run_script(self.yaml_step(gate,'Validate filtered jobs'))
        env=self.ci_gate_environment(selected={},results={});env['SEMVER_REQUIRED']='true'
        for key in ('SEMVER_LINUX','SEMVER_MACOS','SEMVER_WINDOWS','SEMVER_SIGN'):env[key]='success'
        got=subprocess.run(['bash','-eu','-o','pipefail','-c',script],env=env,capture_output=True,text=True)
        self.assertEqual(got.returncode,0,got.stderr)
        for key in ('SEMVER_LINUX','SEMVER_MACOS','SEMVER_WINDOWS','SEMVER_SIGN'):
            for result in ('skipped','failure','cancelled'):
                with self.subTest(key=key,result=result):
                    got=subprocess.run(['bash','-eu','-o','pipefail','-c',script],env={**env,key:result},capture_output=True,text=True)
                    self.assertNotEqual(got.returncode,0)
        # A nonqualifying route cannot smuggle a successful native job into skipped mode.
        got=subprocess.run(['bash','-eu','-o','pipefail','-c',script],env={**env,'SEMVER_REQUIRED':'false'},capture_output=True,text=True)
        self.assertNotEqual(got.returncode,0)

    def test_semver_workflow_carriers_have_fixed_subjects_and_deciding_dependencies(self):
        ci=(workflow.REPO/'.github/workflows/ci.yml').read_text();wheels=(workflow.REPO/'.github/workflows/wheels.yml').read_text()
        for target,policy in workflow.SEMVER_NATIVE_JOBS.items():
            block=self.yaml_block(ci,'  '+policy['key']+':')
            self.assertIn('runs-on: '+policy['runner'],block)
            self.assertIn('name: '+policy['name'],block)
            self.assertIn('actions: read',block);self.assertNotIn('id-token: write',block)
            self.assertIn('GIT_CONFIG_VALUE_0: \'false\'',block)
            self.assertIn('semver-native-'+target+'-${{ github.run_id }}-${{ github.run_attempt }}',block)
            self.assertIn('_prepare_release_semver_reuse',block);self.assertIn("'release-semver','all','--target'",block)
        signer=self.yaml_block(ci,'  semver-sign:')
        self.assertIn('needs: [semver-linux, semver-macos, semver-windows]',signer)
        self.assertIn('id-token: write',signer);self.assertIn('attestations: write',signer)
        self.assertIn('toJSON(needs[matrix.producer].outputs)',signer)
        self.assertIn('subject-name: ${{ steps.subject.outputs.name }}',signer)
        self.assertIn('_prepare_release_semver_signing',signer)
        gate=self.yaml_block(ci,'  ci-gate:');self.assertIn('_prepare_release_semver_evidence',gate)
        consumer=self.yaml_block(wheels,'  semver-evidence:')
        self.assertNotIn("if: github.event_name == 'push'",consumer)
        self.assertIn('--release-candidate',consumer);self.assertIn('--refresh-registry',consumer)
        self.assertIn('semver-evidence',self.yaml_block(wheels,'  release-assets:').split('    steps:',1)[0])
        # New diagnostic transport cannot enter any distributed product checksum glob.
        self.assertNotIn('semver-',self.yaml_block(wheels,'  build-wheels:'))
        self.assertNotIn('semver-',self.yaml_block(wheels,'  cli-assets:'))
    def test_semver_signed_subject_separates_bound_identities_and_refuses_invalid_associations(self):
        target = 'x86_64-unknown-linux-gnu'
        attempt = {'target': target, 'run_id': '101', 'run_attempt': 1, 'source_head': 'd' * 40,
                   'source_ref': 'refs/heads/sprint/s96',
                   'native_job': {'id': 7, 'name': workflow.SEMVER_NATIVE_JOBS[target]['name']},
                   'native_artifact': {'id': 19, 'name': 'semver-native-' + target + '-101-1',
                                       'digest': 'sha256:' + 'a' * 64,
                                       'workflow_run': {'id': 101, 'head_sha': 'd' * 40}}}
        subject = workflow._semver_signed_subject(attempt)
        self.assertEqual(subject, 'semver-' + target + '-job7-artifact19-' + 'a' * 64 + '.tar')
        for field in ('native-id', 'digest'):
            with self.subTest(identity=field):
                changed = copy.deepcopy(attempt)
                if field == 'native-id':
                    changed['native_job']['id'] = 8
                else:
                    changed['native_artifact']['digest'] = 'sha256:' + 'b' * 64
                self.assertNotEqual(workflow._semver_signed_subject(changed), subject)
        for field in ('target', 'name', 'digest', 'native-id', 'parent', 'head'):
            with self.subTest(refusal=field):
                changed = copy.deepcopy(attempt)
                if field == 'target': changed['target'] = 'aarch64-apple-darwin'
                elif field == 'name': changed['native_artifact']['name'] += '-swapped'
                elif field == 'digest': changed['native_artifact']['digest'] = 'sha256:' + 'g' * 64
                elif field == 'native-id': changed['native_job']['id'] = 0
                elif field == 'parent': changed['native_artifact']['workflow_run']['id'] = 102
                else: changed['native_artifact']['workflow_run']['head_sha'] = 'e' * 40
                with self.assertRaises(ValueError): workflow._semver_signed_subject(changed)

    def test_semver_windows_role_resolution_prefers_longest_prefix_and_refuses_conflicts(self):
        target = 'x86_64-pc-windows-msvc'
        roles = [{'producer_prefix': r'C:\work', 'role': 'workspace'},
                 {'producer_prefix': r'C:\work\rows\one', 'role': 'generated'}]
        self.assertEqual(workflow._semver_resolve_role(r'c:\WORK\rows\one\Cargo.toml', roles, target), 'generated')
        self.assertEqual(workflow._semver_resolve_role(r'C:\work\rows\two\Cargo.toml', roles, target), 'workspace')
        roles.append({'producer_prefix': r'c:\WORK\rows\ONE', 'role': 'conflict'})
        with self.assertRaisesRegex(ValueError, 'conflicting'):
            workflow._semver_resolve_role(r'C:\work\rows\one\Cargo.toml', roles, target)
        with self.assertRaisesRegex(ValueError, 'no authenticated role'):
            workflow._semver_resolve_role(r'C:\workspace\Cargo.toml', roles, target)

    def test_semver_retained_metadata_and_process_paths_refuse_traversal_and_symlinks_with_valid_hashes(self):
        with tempfile.TemporaryDirectory(prefix='f275-bound-') as directory:
            root = Path(directory) / 'root'
            root.mkdir()
            outside = Path(directory) / 'outside'
            outside.mkdir()
            for name in ('metadata.stdout', 'metadata.process.json'):
                with self.subTest(role=name):
                    payload = b'{"synthetic":true}\n'
                    (root / name).write_bytes(payload)
                    (outside / name).write_bytes(payload)
                    reference = {'path': name, 'sha256': hashlib.sha256(payload).hexdigest(), 'bytes': len(payload)}
                    self.assertEqual(workflow._semver_bound_file(root, reference), root / name)
                    (root / ('alias-' + name)).symlink_to(outside / name)
                    (root / 'alias-dir').symlink_to(outside, target_is_directory=True) if not (root / 'alias-dir').exists() else None
                    for path in ('../outside/' + name, 'alias-' + name, 'alias-dir/' + name):
                        with self.subTest(path=path), self.assertRaises(ValueError):
                            workflow._semver_bound_file(root, {**reference, 'path': path})

    def test_semver_native_setup_refuses_split_inherited_path_before_tool_execution(self):
        target = 'x86_64-unknown-linux-gnu'
        with tempfile.TemporaryDirectory(prefix='f275-tools-') as directory:
            root = Path(directory)
            rust = root / 'sysroot' / 'bin'
            other = root / 'other'
            payload = root / 'payload'
            for path in (rust, other, payload): path.mkdir(parents=True)
            for name in ('rustc', 'cargo', 'rustdoc'):
                for folder in (rust, other):
                    binary = folder / name
                    binary.write_text('synthetic ' + name + str(folder))
                    binary.chmod(0o700)
            calls = []
            def run(argv, cwd, env, destination, name, timeout=3600):
                calls.append(name)
                if name == 'sysroot': output = str(rust.parent)
                elif name in ('rustc', 'cargo', 'rustdoc'):
                    output = name + ' 1.97.1\n' + ('host: ' + target + '\n' if name == 'rustc' else '')
                else: self.fail('Unnecessary command reached: ' + name)
                (Path(destination) / (name + '.stdout')).write_text(output)
                return {'exit': 0, 'timed_out': False, 'launch_error': None}
            with patch.object(workflow, '_semver_run', side_effect=run), self.assertRaisesRegex(ValueError, 'bare inner tool differs'):
                workflow._semver_native_setup(root / 'unused-semver', target, payload, {'PATH': str(other)})
            self.assertEqual(calls, ['sysroot', 'rustc', 'cargo', 'rustdoc'])
            self.assertFalse((payload / 'setup' / 'inner-tools.json').exists())

    def test_semver_packet_freeze_and_unpack_roundtrip_authenticates_actual_payload(self):
        with tempfile.TemporaryDirectory(prefix='f275-packet-') as directory:
            root = Path(directory)
            output = root / 'output'
            (output / 'payload' / 'rows').mkdir(parents=True)
            raw = b'{"synthetic_payload_only":true}\n'
            (output / 'payload' / 'rows' / 'row.json').write_bytes(raw)
            receipt = {'target': 'x86_64-unknown-linux-gnu', 'complete': False}
            packet = workflow._semver_freeze_packet(output, receipt)
            loaded = workflow._semver_unpack_packet(packet, root / 'unpacked')
            self.assertEqual(loaded, receipt)
            self.assertEqual((root / 'unpacked/payload/rows/row.json').read_bytes(), raw)
            self.assertEqual(workflow._semver_read(output / 'packet.json')['sha256'], workflow._semver_hash(packet))
            # A changed retained payload with an unchanged receipt must be refused.
            import tarfile
            import io
            damaged = root / 'damaged.tar'
            with tarfile.open(packet) as original, tarfile.open(damaged, 'w:') as changed:
                for member in original:
                    data = original.extractfile(member).read()
                    if member.name == 'payload/rows/row.json': data = b'X' * len(data)
                    changed.addfile(member, io.BytesIO(data))
            with self.assertRaises(ValueError): workflow._semver_unpack_packet(damaged, root / 'damaged-unpacked')

    @contextlib.contextmanager
    def _semver_owned_authority_fixture(self, *, current=False, gate_complete=True, owner=False,
                                        source_match=True, native_outcome='success', missing_native=False,
                                        canceled_without_jobs=False):
        with tempfile.TemporaryDirectory(prefix='f275-collector-') as directory, contextlib.ExitStack() as stack:
            root = Path(directory)
            scratch = root / 'scratch'
            current_file = root / 'CURRENT_SPRINT.md'
            current_file.write_text('# Current Sprint, S96\n\n**Validation-only**: yes\n')
            stack.enter_context(patch.multiple(workflow, SCRATCH=scratch, CURRENT_SPRINT=current_file))
            roles = ('scripts/sprint_workflow.py', '.github/workflows/ci.yml',
                     '.github/workflows/wheels.yml', 'rust-toolchain.toml')
            blobs = {name: str(index) * 40 for index, name in enumerate(roles, 1)}
            source = {'files': {name: 'a' * 64 for name in roles}, 'sha256': 'b' * 64,
                      'git_blobs': blobs}
            stack.enter_context(patch.object(workflow, '_semver_source', return_value=source))
            stack.enter_context(patch.object(workflow, '_semver_policy', return_value='c' * 64))
            stack.enter_context(patch.object(workflow, '_semver_git_blobs', return_value=blobs))
            def process(argv, **kwargs):
                self.assertEqual(argv, ['git', 'rev-parse', 'HEAD'])
                return type('Completed', (), {'stdout': 'd' * 40 + '\n'})()
            stack.enter_context(patch.object(workflow.subprocess, 'run', side_effect=process))
            environment = dict(os.environ)
            for key in ('GITHUB_JOB', 'GITHUB_RUN_ID', 'GITHUB_RUN_ATTEMPT'):
                environment.pop(key, None)
            if current:
                environment.update(GITHUB_JOB='ci-gate', GITHUB_RUN_ID='101', GITHUB_RUN_ATTEMPT='1')
            stack.enter_context(patch.dict(os.environ, environment, clear=True))
            existing = {'schema_version': workflow.SCHEMA_VERSION, 'features': {'F-X275': {'state': 'running'}},
                        'verification': {'full': 'pending'}, 'reviewer': 'retained'}
            workflow.save('S96', existing)
            run = {'id': 101, 'workflow_id': 19, 'repository': {'id': 1164240333},
                   'head_repository': {'id': 1164240333}, 'event': 'workflow_dispatch',
                   'head_branch': 'sprint/s96', 'head_sha': 'd' * 40, 'run_attempt': 1,
                   'status': 'completed' if gate_complete else 'in_progress',
                   'conclusion': 'success' if gate_complete else None,
                   'run_started_at': '2026-10-30T08:59:00Z', 'updated_at': '2026-10-30T10:00:00Z'}
            jobs = []
            artifacts = []
            for index, (target, policy) in enumerate(workflow.SEMVER_NATIVE_JOBS.items(), 1):
                def job(name, ident, complete=True, outcome='success'):
                    return {'id': ident, 'name': name, 'status': 'completed' if complete else 'in_progress',
                            'conclusion': outcome if complete else None, 'started_at': '2026-10-30T09:00:00Z',
                            'completed_at': '2026-10-30T09:30:00Z' if complete else None,
                            'runner_group_name': 'GitHub Actions', 'labels': [policy['runner']]}
                if not missing_native:
                    jobs.append(job(policy['name'], index, outcome=native_outcome))
                jobs.append(job('SemVer sign (' + target + ')', index + 10))
                artifacts.append({'id': index + 1000, 'name': f'semver-proof-{target}-101-1', 'expired': False})
            jobs.append(job('CI gate', 99, complete=gate_complete))
            if owner:
                jobs.append(job('Owner unchanged compatibility corpus', 100))
            if canceled_without_jobs:
                run.update(status='completed', conclusion='cancelled')
                jobs.clear()
                artifacts.clear()
            calls = []
            def api(endpoint, destination, sequence, *, paginated=False):
                calls.append(endpoint)
                if endpoint == '/repos/tensorbee/rdocx':
                    payload = {'id': 1164240333, 'owner': {'id': 263075749}, 'full_name': 'tensorbee/rdocx', 'private': False}
                elif endpoint.endswith('/actions/workflows/ci.yml'):
                    payload = {'id': 19, 'path': '.github/workflows/ci.yml'}
                elif endpoint.endswith('/runs?per_page=100'):
                    payload = {'total_count': 1, 'workflow_runs': [run]}
                elif '/git/trees/' in endpoint:
                    tree = dict(blobs)
                    if not source_match:
                        tree['.github/workflows/ci.yml'] = 'e' * 40
                    payload = {'truncated': False, 'tree': [{'path': name, 'sha': digest, 'type': 'blob'} for name, digest in tree.items()]}
                elif endpoint.endswith('/artifacts?per_page=100'):
                    payload = {'total_count': len(artifacts), 'artifacts': artifacts}
                elif endpoint.endswith('/attempts/1'):
                    payload = run
                elif endpoint.endswith('/attempts/1/jobs?per_page=100'):
                    payload = {'total_count': len(jobs), 'jobs': jobs}
                else:
                    self.fail('Unexpected API endpoint: ' + endpoint)
                raw_file = Path(destination) / f'synthetic-api-{sequence}.json'
                workflow._semver_write(raw_file, payload)
                return [copy.deepcopy(payload)], {'endpoint': endpoint, 'synthetic_file': raw_file.name}
            stack.enter_context(patch.object(workflow, '_semver_api', side_effect=api))
            yield {'root': root, 'scratch': scratch, 'existing': existing, 'calls': calls, 'scope': {'scope': 'all'}}

    def _assert_semver_preserved_prior_state(self, fixture):
        after = workflow.load('S96')
        after.pop('semver_authority', None)
        self.assertEqual(after, fixture['existing'])

    def test_semver_collector_excludes_only_started_source_qualified_owner_attempts(self):
        for source_match in (True, False):
            with self.subTest(source_match=source_match), self._semver_owned_authority_fixture(owner=True, source_match=source_match) as fixture:
                context, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
                self.assertEqual(context['status'], 'complete')
                self.assertEqual(len(catalog['excluded_owner_attempts']), int(source_match))
                self.assertEqual(catalog['attempts'], [])
                self.assertEqual(any('/attempts/1/jobs?' in endpoint for endpoint in fixture['calls']), source_match)
                self._assert_semver_preserved_prior_state(fixture)

    def test_semver_collector_retains_normal_missing_and_failed_native_jobs(self):
        for missing, outcome, expected in ((True, 'success', 'incomplete'), (False, 'failure', 'failed')):
            with self.subTest(expected=expected), self._semver_owned_authority_fixture(missing_native=missing, native_outcome=outcome) as fixture:
                _, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
                self.assertEqual(catalog['excluded_owner_attempts'], [])
                self.assertEqual(len(catalog['attempts']), len(workflow.SEMVER_NATIVE_JOBS))
                self.assertEqual({row['status'] for row in catalog['attempts']}, {expected})
                self._assert_semver_preserved_prior_state(fixture)

    def test_semver_collector_orders_terminal_missing_jobs_before_a_later_success(self):
        with self._semver_owned_authority_fixture(canceled_without_jobs=True) as fixture:
            _, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
            for canceled in catalog['attempts']:
                self.assertEqual(canceled['status'], 'incomplete')
                self.assertEqual(canceled['completed'], '2026-10-30T10:00:00Z')
                prior = {**canceled, 'row_key': 'native-union', 'input_sha256': 'same-source'}
                successor = {**prior, 'id': '102:1:' + prior['target'], 'run_id': '102',
                             'started': '2026-10-30T10:01:00Z', 'completed': '2026-10-30T10:30:00Z',
                             'status': 'success'}
                self.assertEqual(workflow.select_semver_attempt([prior, successor]), successor)

    def test_semver_collector_leaves_open_attempt_with_missing_jobs_unordered(self):
        with self._semver_owned_authority_fixture(gate_complete=False, missing_native=True) as fixture:
            _, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
            for pending in catalog['attempts']:
                self.assertEqual(pending['status'], 'incomplete')
                self.assertIsNone(pending['completed'])

    def test_semver_collector_keeps_runs_with_late_native_jobs_incomparable(self):
        with self._semver_owned_authority_fixture() as fixture:
            _, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
            for active in catalog['attempts']:
                observed = {**active, 'row_key': 'native-union', 'input_sha256': 'same-source'}
                prior = {**observed, 'id': '100:1:' + active['target'], 'run_id': '100',
                         'started': '2026-10-30T08:30:00Z', 'completed': '2026-10-30T08:59:30Z',
                         'status': 'incomplete'}
                with self.assertRaisesRegex(ValueError, 'incomparable deciding attempts'):
                    workflow.select_semver_attempt([prior, observed])

    def test_semver_current_gate_consumes_finished_native_and_sign_jobs_external_waits(self):
        for current, expected in ((True, 'success'), (False, 'in_progress')):
            with self.subTest(current=current), self._semver_owned_authority_fixture(current=current, gate_complete=False) as fixture:
                context, catalog = workflow._collect_release_semver_authority('S96', fixture['scope'])
                self.assertEqual(context['purpose'], 'current-gate' if current else 'external')
                self.assertEqual(len(catalog['attempts']), len(workflow.SEMVER_NATIVE_JOBS))
                self.assertEqual({row['status'] for row in catalog['attempts']}, {expected})
                loaded_context, loaded_catalog = workflow._load_release_semver_authority('S96', fixture['scope'])
                self.assertEqual(loaded_context, context)
                self.assertEqual(loaded_catalog, catalog)
                self._assert_semver_preserved_prior_state(fixture)

    def test_semver_frozen_loader_refuses_absent_authority_without_changing_state(self):
        with self._semver_owned_authority_fixture() as fixture:
            before = workflow.state_path('S96').read_bytes()
            with self.assertRaisesRegex(ValueError, 'absent/incomplete'):
                workflow._load_release_semver_authority('S96', fixture['scope'])
            self.assertEqual(workflow.state_path('S96').read_bytes(), before)

    def test_semver_frozen_loader_refuses_mismatched_context_without_changing_state(self):
        with self._semver_owned_authority_fixture() as fixture:
            context, _ = workflow._collect_release_semver_authority('S96', fixture['scope'])
            for key, replacement in (('source_identity', '0' * 64), ('policy_identity', '0' * 64), ('scope', {'scope': 'other'})):
                with self.subTest(key=key):
                    data = workflow.load('S96')
                    data['semver_authority'] = {**context, key: replacement}
                    workflow.save('S96', data)
                    before = workflow.state_path('S96').read_bytes()
                    with self.assertRaisesRegex(ValueError, 'context differs'):
                        workflow._load_release_semver_authority('S96', fixture['scope'])
                    self.assertEqual(workflow.state_path('S96').read_bytes(), before)
            self._assert_semver_preserved_prior_state(fixture)

    def test_semver_frozen_loader_refuses_evidence_state_and_catalog_aliases(self):
        with self._semver_owned_authority_fixture() as fixture:
            context, _ = workflow._collect_release_semver_authority('S96', fixture['scope'])
            alias = fixture['root'] / 'evidence-alias'
            alias.symlink_to(fixture['scratch'], target_is_directory=True)
            for evidence, message in ((fixture['scratch'], 'aliases supplied evidence'),
                                      (alias, 'aliases supplied evidence'),
                                      (Path(context['catalog_path']).parent, 'catalog is inside supplied evidence')):
                with self.subTest(evidence=evidence):
                    before = workflow.state_path('S96').read_bytes()
                    with self.assertRaisesRegex(ValueError, message):
                        workflow._load_release_semver_authority('S96', fixture['scope'], [evidence])
                    self.assertEqual(workflow.state_path('S96').read_bytes(), before)
            self._assert_semver_preserved_prior_state(fixture)


    def test_semver_inventory_equal_yanked_and_publication_order(self):
        def inventory(versions):
            return {'meta': {'total': len(versions), 'next_page': None}, 'versions': [
                {'id': i+1, 'crate': 'oxml-opc', 'num': v, 'yanked': y, 'checksum': str(i+1)*64,
                 'dl_path': '/api/v1/crates/oxml-opc/'+v+'/download'} for i,(v,y) in enumerate(versions)]}
        data=inventory([('0.15.0',False),('0.15.2',True),('0.16.0',False),('0.15.1-beta.1',False)])
        got=workflow.select_semver_inventory('oxml-opc','0.15.0',data)
        self.assertEqual([r['num'] for r in got['baselines']],['0.15.0'])
        self.assertTrue(got['candidate_occupied'])
        with self.assertRaisesRegex(ValueError,'exceed'):
            workflow.select_semver_inventory('oxml-opc','0.15.1',data,release_candidate=True)
        self.assertTrue(workflow.select_semver_inventory('oxml-opc','0.15.3',data,release_candidate=True)['publication_checked'])
        self.assertEqual([r['num'] for r in workflow.select_semver_inventory('oxml-opc','0.15.2',data)['baselines']],['0.15.0','0.15.2'])
        for value in ('+0.15.0','0.015.0','0.15.0-01','0.15','٠.15.0'):
            with self.subTest(value=value),self.assertRaises(ValueError):workflow.parse_semver(value)
        for mutate in (lambda d:d['meta'].update(total=99),lambda d:d['meta'].update(next_page='next'),lambda d:d['versions'].append(d['versions'][0])):
            broken=copy.deepcopy(data);mutate(broken)
            with self.assertRaises(ValueError):workflow.select_semver_inventory('oxml-opc','0.15.0',broken)

    def test_semver_actual_command_routes_execute_and_frozen_consume(self):
        def args(**changes):
            values=dict(scope='all',target=None,tool=None,output=None,check_evidence=[['evidence']],reuse_evidence=[],refresh_registry=0,release_candidate=0)
            values.update(changes);return argparse.Namespace(**values)
        scope={'scope':'all'}
        with patch.object(workflow,'_semver_scope',return_value=scope),patch.object(workflow,'_execute_release_semver',return_value=0) as execute:
            self.assertEqual(workflow.cmd_release_semver(args(target=['native'],tool=['tool'],output=['new'],check_evidence=None,reuse_evidence=['one','two'])),0)
            self.assertEqual(execute.call_args.args[2]['directories'],[Path('one').resolve(),Path('two').resolve()])
        with patch.object(workflow,'_semver_scope',return_value=scope),patch.object(workflow,'_semver_authority_location',return_value=('S96',Path('state'))),patch.object(workflow,'_load_release_semver_authority',return_value=({'authority':'independent'},{'attempts':[]})),patch.object(workflow,'_consume_release_semver',return_value={'complete':True}) as consume,contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(workflow.cmd_release_semver(args(refresh_registry=1)),0)
            self.assertTrue(consume.call_args.kwargs['refresh_registry'])
            self.assertFalse(consume.call_args.kwargs['release_candidate'])
        with patch.object(workflow,'_semver_scope',side_effect=AssertionError('must validate mode first')):
            with contextlib.redirect_stderr(io.StringIO()):self.assertEqual(workflow.cmd_release_semver(args(reuse_evidence=['forbidden'])),2)

    def test_semver_reuse_requires_original_immutable_row_and_context(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);context={k:{} for k in ('tool','rust','source','target','policy','producer','environment')}
            original={'input':{'crate':'x'},'result':{'complete':True},'status':'success'}
            copied={**original,'origin_context':context,'reused_from':{'packet_sha256':'old','original_attempt':'old-attempt','original_row':'row'}}
            packets=[]
            for digest,attempt,row in [('old','old-attempt',original),('new','new-attempt',copied)]:
                path=root/digest/'payload';path.mkdir(parents=True);workflow._semver_write(path/'row.json',row)
                packets.append({'root':path.parent,'packet_sha256':digest,'attempt':{'id':attempt},'receipt':{**context,'rows':{'row':{'path':'row.json'}}}})
            by_digest={p['packet_sha256']:p for p in packets}
            self.assertTrue(workflow._semver_check_reused_origin(packets[1],'row',by_digest))
            with self.assertRaisesRegex(ValueError,'missing'):workflow._semver_check_reused_origin(packets[1],'row',{'new':packets[1]})
            copied['result']={'complete':'relabeled'};(root/'new/payload/row.json').unlink();workflow._semver_write(root/'new/payload/row.json',copied)
            with self.assertRaisesRegex(ValueError,'differs'):workflow._semver_check_reused_origin(packets[1],'row',by_digest)

    def test_semver_execute_reuse_filters_latest_failure_and_releases_unused_roots(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);packets=[]
            for index in range(2):
                owned=root/str(index);owned.mkdir()
                packets.append({'owned_parent':owned,'packet_sha256':str(index),'attempt':{'id':str(index)},'receipt':{'rows':{'r'+str(index):{'input':{'row':index}}}}})
            with patch.object(workflow,'_semver_authority_location',return_value=('S96',None)),patch.object(workflow,'_load_release_semver_authority',return_value=({},{})),patch.object(workflow,'_semver_verified_directories',return_value=packets),patch.object(workflow,'_semver_check_reused_origin',return_value=True),patch.object(workflow,'_semver_attempt_for_row',side_effect=[{'id':'0'},ValueError('newer failure')]):
                reused=workflow._semver_execute_reuse({'scope':'all'},[root])
            self.assertEqual(set(reused),{'r0'});self.assertTrue(packets[0]['owned_parent'].exists());self.assertFalse(packets[1]['owned_parent'].exists())

    def test_semver_frozen_consumer_requires_union_and_latest_rows_without_fetch(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);packets=[];attempts=[]
            for index,target in enumerate(workflow.SEMVER_NATIVE_TOOLS):
                owned=root/target;owned.mkdir()
                attempt={'id':str(index),'target':target,'current_source_equivalent':True,'source_head':'head'};attempts.append(attempt)
                packets.append({'owned_parent':owned,'root':owned,'packet_sha256':str(index),'attempt':attempt,'receipt':{'rows':{'row':{'input':{'target':target}}}}})
            with patch.object(workflow,'_semver_verified_directories',return_value=packets),patch.object(workflow,'select_semver_attempt',side_effect=lambda rows:rows[0]),patch.object(workflow,'_semver_required_rows',return_value={'row'}),patch.object(workflow,'_semver_check_reused_origin',return_value=True),patch.object(workflow,'_semver_attempt_for_row',side_effect=lambda catalog,row:next(a for a in attempts if a['target']==row['target'])),patch.object(workflow,'_semver_registry',side_effect=AssertionError('offline must not fetch')):
                result=workflow._consume_release_semver({'scope':'all'},[root],{'purpose':'external','source_identity':'source','head':'head','cutoff':'frozen','catalog_sha256':'catalog'},{'attempts':attempts})
            self.assertTrue(result['complete']);self.assertEqual(len(result['native']),3);self.assertFalse(result['registry_refreshed']);self.assertTrue(all(not p['owned_parent'].exists() for p in packets))

    def test_semver_failed_retention_preserves_available_bytes(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory);work=root/'client';(work/'src').mkdir(parents=True);(work/'src/lib.rs').write_bytes(b'actual failed input');(work/'Cargo.toml').write_bytes(b'actual manifest')
            destination=root/'saved';destination.mkdir()
            workflow._semver_preserve_failed_client(work,destination,ValueError('actual failure'))
            self.assertEqual((destination/'failed/client/src/lib.rs').read_bytes(),b'actual failed input')
            self.assertIn('not compile-pass',workflow._semver_read(destination/'failed-retention.json')['qualification'])
            self.assertTrue((work/'src/lib.rs').exists())

    def test_semver_git_blob_identity_preserves_actual_crlf_difference(self):
        with tempfile.TemporaryDirectory() as directory,patch.object(workflow,'REPO',Path(directory)):
            path=Path(directory)/'source';path.write_bytes(b'a\nb\n');lf=workflow._semver_git_blobs(['source'])
            path.write_bytes(b'a\r\nb\r\n');crlf=workflow._semver_git_blobs(['source'])
            self.assertNotEqual(lf,crlf);self.assertEqual(path.read_bytes(),b'a\r\nb\r\n')

    def test_semver_uses_the_short_runner_temp_root_on_windows(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            runner_temp = root / "runner"
            default_temp = root / "default"
            runner_temp.mkdir()
            default_temp.mkdir()
            with patch.dict(os.environ, {"RUNNER_TEMP": str(runner_temp)}), patch.object(
                tempfile, "tempdir", str(default_temp)
            ):
                for platform, expected in (("win32", runner_temp), ("darwin", default_temp)):
                    with self.subTest(platform=platform), patch.object(sys, "platform", platform):
                        self.assertEqual(workflow._semver_external_work("row-").parent, expected)

    def test_semver_api_command_uses_the_producer_manifest_path_syntax(self) -> None:
        for target, manifest in (
            ("x86_64-pc-windows-msvc", r"crates\rdocx\Cargo.toml"),
            ("x86_64-unknown-linux-gnu", "crates/rdocx/Cargo.toml"),
            ("aarch64-apple-darwin", "crates/rdocx/Cargo.toml"),
        ):
            with self.subTest(target=target):
                self.assertEqual(
                    workflow._semver_api_argv("tool", "rdocx", "baseline", target, "all"),
                    ["tool", "check-release", "--manifest-path", manifest, "--package",
                     "rdocx", "--baseline-root", "baseline", "--target", target,
                     "--all-features", "--color", "never", "--verbose"],
                )

    def test_release_semver_cli_valid_evidence_mode_refuses_without_authority(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            missing = root / "untrusted-evidence"
            invoke_with_empty_scratch = (
                "import sys; from pathlib import Path; "
                "from scripts import sprint_workflow; "
                "sprint_workflow.SCRATCH = Path(sys.argv.pop(1)); "
                "raise SystemExit(sprint_workflow.main())"
            )
            result = subprocess.run(
                [sys.executable, "-c", invoke_with_empty_scratch, str(root / "scratch"),
                 "release-semver", "all", "--check-evidence", str(missing)],
                cwd=workflow.REPO, capture_output=True, text=True,
            )
            self.assertEqual(result.returncode, 1, result.stderr)
            self.assertIn("authority", result.stderr.lower())
            self.assertFalse(missing.exists())

    def test_release_semver_cli_invalid_modes_do_not_create_output(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "must-not-exist"
            for arguments in (
                ["all", "--check-evidence", directory, "--release-candidate"],
                ["all", "--target", "aarch64-apple-darwin", "--tool", "absent", "--output", str(output), "--check-evidence", directory],
                ["all", "--target", "aarch64-apple-darwin", "--tool", "absent", "--output", str(output), "--refresh-registry"],
                ["v0.17.0", "--check-evidence", directory, "--reuse-evidence", directory],
            ):
                with self.subTest(arguments=arguments):
                    result = subprocess.run(
                        [sys.executable, str(workflow.REPO / "scripts/sprint_workflow.py"),
                         "release-semver", *arguments], cwd=workflow.REPO,
                        capture_output=True, text=True,
                    )
                    self.assertEqual(result.returncode, 2, result.stderr)
                    self.assertFalse(output.exists())

    def test_s96_release_targets_match_exact_prepared_families(self) -> None:
        root = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        self.assertEqual(root["workspace"]["package"]["version"], "0.19.0")
        for distribution, version, tag, count in (
            ("rdocx", "0.19.0", "v0.19.0", 7),
            ("rpptx", "0.17.1", "rpptx-v0.17.1", 15),
        ):
            with self.subTest(distribution=distribution):
                family = workflow.validate_unified_release_family(tag)
                self.assertEqual(family["version"], version)
                self.assertEqual(len(workflow.RELEASE_CRATES[distribution]), count)
                project = tomllib.loads((workflow.REPO / f"crates/{distribution}-py/pyproject.toml").read_text())
                self.assertEqual(project["project"]["version"], version)
        # Keep the published-history check independent of prepared versions.
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        for tag in ("v0.17.0", "rpptx-v0.15.0"):
            with self.subTest(published_tag=tag):
                notes = workflow.render_release_notes(changelog, tag)
                for heading in ("Highlights", "Added", "Fixed", "Compatibility", "Contributors"):
                    self.assertIn(f"### {heading}\n", notes)
        for stale_tag in ("v0.16.5", "rpptx-v0.14.5", "v0.17.0", "rpptx-v0.15.0"):
            with self.subTest(stale_tag=stale_tag), self.assertRaises(ValueError):
                workflow.validate_unified_release_family(stale_tag)
        wasm = tomllib.loads((workflow.REPO / "crates/rpptx-wasm/Cargo.toml").read_text())
        self.assertEqual(wasm["package"]["version"], "0.17.1")
        self.assertFalse(wasm["package"]["publish"])

    def test_s954_release_notes_keep_exact_family_contribution_inventory(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        expected = {
            "v0.16.4": ({402, 404, 405, 406, 407, 408},
                         {409, 410, 411, 412, 413, 414, 415,
                          416, 417, 418, 419, 420, 421, 422}),
            "rpptx-v0.14.4": ({403}, {413, 416}),
        }
        for tag, (issues, pulls) in expected.items():
            notes = workflow.render_release_notes(changelog, tag)
            self.assertEqual({int(n) for n in re.findall(r"rdocx/issues/(\d+)", notes)}, issues)
            self.assertEqual({int(n) for n in re.findall(r"rdocx/pull/(\d+)", notes)}, pulls)
            credits = notes.split("### Contributors\n", 1)[1]
            self.assertIn("[@hadim](https://github.com/hadim)", credits)
            for number in issues:
                self.assertIn(f"/issues/{number})", credits)
            for number in pulls:
                self.assertIn(f"/pull/{number})", credits)
        word = workflow.render_release_notes(changelog, "v0.16.4")
        for clause in ("Arc<Vec<u8>>", "Arc::new", "Arc::make_mut", "Into",
                       "unreduced", "retest"):
            self.assertIn(clause, word)
        ppt = workflow.render_release_notes(changelog, "rpptx-v0.14.4")
        for clause in ("Arc<Vec<u8>>", "LinearOpacityMask", "hard-clip", "PDF", "Held entrance-wipe"):
            self.assertIn(clause, ppt)

    def test_s96_release_notes_preserve_published_s954_history(self) -> None:
        # Immutable published .4 suffix at 24af95d3, including both families.
        changelog = (workflow.REPO / "CHANGELOG.md").read_bytes()
        published = changelog[changelog.index(b"## v0.16.4\n"):]
        self.assertEqual(hashlib.sha256(published).hexdigest(),
                         "50b3e43c22f44f276537eea506b1e40136945fb8f9228d64a4bf50f5d4c244f8")

    def test_s961_release_notes_preserve_published_v0170_history(self) -> None:
        # Immutable published v0.17.0 suffix at eb980e94c, including both families.
        changelog = (workflow.REPO / "CHANGELOG.md").read_bytes()
        published = changelog[changelog.index(b"## v0.17.0\n"):]
        self.assertEqual(hashlib.sha256(published).hexdigest(),
                         "ba85e5a908604fbc2a88904d097f4f52e24dc859cc0208429519717e5e9b5195")

    def test_s96_release_notes_keep_exact_family_contribution_inventory(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        for tag, issues, pulls, users in (
            ("v0.17.0", {423, 424, 425, 426, 429, 430, 432, 433, 434, 435, 436, 437, 445},
             {427, 428, 439, 440, 441, 442, 443, 444},
             {"set2374", "hadim", "arthrod", "lawrenceakka"}),
            ("rpptx-v0.15.0", {429, 431, 433, 435, 436, 437},
             {438, 439, 440, 442, 443}, {"hadim", "arthrod"}),
        ):
            with self.subTest(tag=tag):
                self.assertIn(f"## {tag}\n", changelog)
                notes = workflow.render_release_notes(changelog, tag)
                self.assertEqual({int(n) for n in re.findall(r"rdocx/issues/(\d+)", notes)}, issues)
                self.assertEqual({int(n) for n in re.findall(r"rdocx/pull/(\d+)", notes)}, pulls)
                credits = notes.split("### Contributors\n", 1)[1]
                for user in users:
                    self.assertIn(f"[@{user}](https://github.com/{user})", credits)
                for number in issues:
                    self.assertIn(f"/issues/{number})", credits)
                for number in pulls:
                    self.assertIn(f"/pull/{number})", credits)

    def test_s954_release_notes_preserve_published_history(self) -> None:
        # Published S95.3 changelog suffix at a57be365, not new release content.
        changelog = (workflow.REPO / "CHANGELOG.md").read_bytes()
        published = changelog[changelog.index(b"## v0.16.3\n"):]
        self.assertEqual(hashlib.sha256(published).hexdigest(),
                         "dd636f9d967ef1a09cdd4c3e47b5a7096b77ba01700a5cf33741785a3d672e11")

    def test_cli_archive_validator_rejects_duplicate_member_payloads(self) -> None:
        import warnings

        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        job = publish[publish.index("  cli-assets:"):]
        start = job.index("          import os\n")
        end = job.index("\n          PY", start)
        consumer = textwrap.dedent(job[start:end])
        self.assertIn("members =", consumer)
        repository = workflow.REPO
        readmes = {family: (repository / f"crates/{family}-cli/README.md").read_bytes()
                   for family in ("rdocx", "rpptx")}
        license_bytes = (repository / "LICENSE").read_bytes()
        targets = ["x86_64-unknown-linux-gnu", "aarch64-unknown-linux-gnu",
                   "x86_64-unknown-linux-musl", "x86_64-apple-darwin",
                   "aarch64-apple-darwin", "x86_64-pc-windows-msvc"]
        outcomes = []
        real_tar_open = tarfile.open

        class MemoryArchive(io.BytesIO):
            def __init__(self, name, data):
                super().__init__(data)
                self.name = name
                self.suffix = ".zip" if name.endswith(".zip") else ".gz"
            def is_file(self):
                return True
            def __lt__(self, other):
                return self.name < other.name

        def evaluate(event, duplicate_format=None, duplicate_name=None):
            families = ("rdocx", "rpptx") if event == "workflow_dispatch" else ("rdocx",)
            archives = []
            for family in families:
                for target in targets:
                    windows = target.endswith("msvc")
                    executable = family + (".exe" if windows else "")
                    members = [(executable, b"synthetic nonempty executable bytes"),
                               ("README.md", readmes[family]), ("LICENSE", license_bytes)]
                    chosen = family == "rdocx" and target == (
                        targets[-1] if duplicate_format == "zip" else targets[0])
                    if duplicate_format and chosen:
                        # Invalid earlier payload hidden by the old dictionary collapse.
                        selected = executable if duplicate_name == "binary" else duplicate_name
                        members.insert(0, (selected, b"hidden earlier conflicting payload"))
                    stream = io.BytesIO()
                    if windows:
                        with warnings.catch_warnings():
                            warnings.simplefilter("ignore", UserWarning)
                            with zipfile.ZipFile(stream, "w") as archive:
                                for name, payload in members:
                                    archive.writestr(name, payload)
                        suffix = ".zip"
                    else:
                        with real_tar_open(fileobj=stream, mode="w:gz") as archive:
                            for name, payload in members:
                                entry = tarfile.TarInfo(name)
                                entry.size = len(payload)
                                entry.mode = 0o755 if name == executable else 0o644
                                archive.addfile(entry, io.BytesIO(payload))
                        suffix = ".tar.gz"
                    archives.append(MemoryArchive(f"{family}-{target}{suffix}", stream.getvalue()))

            test_receiver = self

            class MemoryPath:
                def __init__(self, name):
                    self.name = name
                def iterdir(self):
                    test_receiver.assertEqual(self.name, "dist")
                    return iter(archives)
                def read_bytes(self):
                    if self.name == "LICENSE":
                        return license_bytes
                    return readmes[self.name.split("/")[1].removesuffix("-cli")]

            def memory_tar_open(name, mode):
                return real_tar_open(fileobj=name, mode=mode)

            namespace = {}
            # Replace imported Path locally, keeping every consumer assertion intact.
            imports, body = consumer.split('tag = os.environ["GITHUB_REF_NAME"]', 1)
            exec(imports, namespace)
            namespace["Path"] = MemoryPath
            with patch.dict(os.environ, GITHUB_EVENT_NAME=event, GITHUB_REF_NAME="v0.16.1"), \
                 patch.object(tarfile, "open", memory_tar_open):
                exec('tag = os.environ["GITHUB_REF_NAME"]' + body, namespace)
            return len(archives)

        for event, expected in [("workflow_dispatch", 12), ("push", 6)]:
            self.assertEqual(evaluate(event), expected)
            outcomes.append({"event": event, "clean_archives": expected, "passed": True})
        for archive_format in ("zip", "tar"):
            for duplicate_name in ("binary", "README.md", "LICENSE"):
                with self.assertRaises(AssertionError):
                    evaluate("workflow_dispatch", archive_format, duplicate_name)

    def test_s95_patch_release_families_match_reviewed_targets(self) -> None:
        targets = {"rdocx": ("0.19.0", "v0.19.0", 7),
                   "rpptx": ("0.17.1", "rpptx-v0.17.1", 15)}
        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        self.assertEqual(workspace["workspace"]["package"]["version"], "0.19.0")
        locked = {(p["name"], p["version"]) for p in
                  tomllib.loads((workflow.REPO / "Cargo.lock").read_text())["package"]}
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        for distribution, (version, tag, count) in targets.items():
            with self.subTest(distribution=distribution):
                family = workflow.validate_unified_release_family(tag)
                self.assertEqual(family["version"], version)
                self.assertEqual(len(workflow.RELEASE_CRATES[distribution]), count)
                for name in (*workflow.RELEASE_CRATES[distribution], f"{distribution}-py"):
                    self.assertIn((name, version), locked)
                historical_tag = {"rdocx": "v0.16.2", "rpptx": "rpptx-v0.14.2"}[distribution]
                notes = workflow.render_release_notes(changelog, historical_tag)
                for section in ("Highlights", "Added", "Fixed", "Compatibility", "Contributors"):
                    self.assertIn(f"### {section}", notes)
                self.assertIn("https://github.com/hadim", notes)
                self.assertIn("https://github.com/tensorbee/rdocx/issues/385", notes)
                self.assertIn("partially addressed", notes)
                self.assertEqual(notes.count("https://github.com/tensorbee/rdocx/issues/386"), 1)
        word = workflow.render_release_notes(changelog, "v0.16.2")
        for detail in ("RenderOptions", "LayoutInput", "ParagraphBlock", "NoteLayout",
                       "OpcError::Zip", "Plain", "stored formatting"):
            self.assertIn(detail, word)
        self.assertIn("https://github.com/Andrewkoro105", word)
        wasm = tomllib.loads((workflow.REPO / "crates/rpptx-wasm/Cargo.toml").read_text())
        self.assertEqual(wasm["package"]["version"], "0.17.1")
        self.assertFalse(wasm["package"]["publish"])

    def test_s95_patch_notes_keep_family_contributions_and_scope(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        expected = {
            "v0.16.2": ({364, 365, 366, 367, 368, 369, 370, 371, 372, 373,
                         378, 379, 380, 382, 383, 384, 385, 386}, {374, 375, 376}),
            "rpptx-v0.14.2": ({379, 380, 383, 385, 386}, {359, 376}),
        }
        for tag, (issues, pulls) in expected.items():
            with self.subTest(tag=tag):
                notes = workflow.render_release_notes(changelog, tag)
                self.assertEqual({int(n) for n in re.findall(r"rdocx/issues/(\d+)", notes)}, issues)
                self.assertEqual({int(n) for n in re.findall(r"rdocx/pull/(\d+)", notes)}, pulls)
                self.assertIn("not merged unchanged", notes)
                self.assertIn("S95.11", notes)
                self.assertIn("Issue 386", notes)
                self.assertIn("partially addressed", notes)
        word = workflow.render_release_notes(changelog, "v0.16.2")
        for clause in ("0.16.x version line", "stored formatting is unchanged",
                       "source breaks", "eighteen hash entries", "four pixel buffers"):
            self.assertIn(clause, word)
        ppt = workflow.render_release_notes(changelog, "rpptx-v0.14.2")
        self.assertIn("new presentation HTML whitespace increment", ppt)
        self.assertIn("MSO_COLOR_TYPE", ppt)
        self.assertIn("MSO_THEME_COLOR", ppt)
        self.assertIn("NOT_THEME_COLOR", ppt)
        self.assertIn("AttributeError", ppt)
        self.assertIn("216", ppt)
        self.assertIn("string setters", ppt)
        self.assertNotIn("requests in Issue 386 remain pending", ppt)
        for clause in ("MSO_COLOR_TYPE", "theme_color", "str | None", "CustomProperties",
                       "line_spacing", "Length", "snapshot", "index"):
            self.assertIn(clause, word)
        for notes in (word, ppt):
            self.assertIn("Python source compatibility", notes)
            self.assertIn("19-attempt", notes)
            self.assertIn("16-group", notes)
            self.assertIn("final paired", notes)
            self.assertNotIn("Issue 386 remain pending", notes)
        self.assertIn("carrier stays 0.12.1", ppt)

    def test_s91_release_families_match_reviewed_versions(self) -> None:
        expected = {"rdocx": ("0.16.1", "v0.16.1", 7),
                    "rpptx": ("0.14.1", "rpptx-v0.14.1", 15)}
        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        locked = {(p["name"], p["version"]) for p in
                  tomllib.loads((workflow.REPO / "Cargo.lock").read_text())["package"]}
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        for distribution, (version, tag, count) in expected.items():
            with self.subTest(distribution=distribution):
                self.assertEqual(len(workflow.RELEASE_CRATES[distribution]), count)
                current_version = (workspace["workspace"]["package"]["version"]
                                   if distribution == "rdocx" else
                                   tomllib.loads((workflow.REPO / "crates/rpptx/Cargo.toml").read_text())["package"]["version"])
                current_tag = ("v" if distribution == "rdocx" else "rpptx-v") + current_version
                self.assertEqual(workflow.validate_unified_release_family(current_tag)["version"], current_version)
                for name in (*workflow.RELEASE_CRATES[distribution], f"{distribution}-py"):
                    self.assertIn((name, current_version), locked)
                notes = workflow.render_release_notes(changelog, tag)
                for section in ("Highlights", "Added", "Fixed", "Compatibility", "Contributors"):
                    self.assertIn(f"### {section}", notes)
                expected_records = {'rdocx': {'issue': [296, 297, 298, 299, 300, 301, 303, 304, 305, 306, 307, 313, 314, 316, 321, 331, 332, 334, 337, 339, 340, 345, 350, 351, 360, 362], 'pr': [294, 302, 315, 317, 319, 320, 322, 325, 328, 330, 333, 336, 338, 341, 342, 343, 354, 356, 359, 361, 363]}, 'rpptx': {'issue': [295, 296, 297, 299, 307, 308, 309, 310, 311, 312, 313, 314, 316, 323, 344, 345, 346, 347, 348, 349, 352, 353, 360], 'pr': [315, 317, 318, 319, 324, 326, 327, 329, 330, 333, 335, 355, 356, 357, 358, 361]}}[distribution]
                actual_records = {(kind, int(number)) for kind, number in re.findall(
                    r"https://github.com/tensorbee/rdocx/(issues|pull)/(\d+)", notes)}
                self.assertEqual(actual_records, {
                    ("issues" if kind == "issue" else "pull", number)
                    for kind, numbers in expected_records.items() for number in numbers})
        for name in ("rdocx-py", "rpptx-py", "rdocx-wasm", "oxml-py-support"):
            manifest = tomllib.loads((workflow.REPO / "crates" / name / "Cargo.toml").read_text())
            self.assertFalse(manifest["package"]["publish"])
        wasm = tomllib.loads((workflow.REPO / "crates/rpptx-wasm/Cargo.toml").read_text())
        self.assertEqual(wasm["package"]["version"], "0.17.1")

    def test_s90_release_families_match_reviewed_versions(self) -> None:
        expected = {
            "rdocx": ("0.16.0", "v0.16.0", {
                "rdocx-opc", "rdocx-oxml", "rdocx-layout", "rdocx-html",
                "rdocx-pdf", "rdocx", "rdocx-cli",
            }),
            "rpptx": ("0.14.0", "rpptx-v0.14.0", {
                "oxml-core", "oxml-opc", "oxml-media", "oxml-layout",
                "oxml-drawing", "oxml-pdf", "oxml-sml", "oxml-cli-support",
                "oxml-chart", "rpptx-oxml", "rpptx-chart", "rpptx-layout",
                "rpptx-render", "rpptx", "rpptx-cli",
            }),
        }
        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        locked = {
            (package["name"], package["version"])
            for package in tomllib.loads((workflow.REPO / "Cargo.lock").read_text())["package"]
        }
        changelog = (workflow.REPO / "CHANGELOG.md").read_text()
        for distribution, (version, tag, selected) in expected.items():
            with self.subTest(distribution=distribution):
                self.assertEqual(set(workflow.RELEASE_CRATES[distribution]), selected)
                current_version = (workspace["workspace"]["package"]["version"]
                                   if distribution == "rdocx" else
                                   tomllib.loads((workflow.REPO / "crates/rpptx/Cargo.toml").read_text())["package"]["version"])
                current_tag = ("v" if distribution == "rdocx" else "rpptx-v") + current_version
                family = workflow.validate_unified_release_family(current_tag)
                self.assertEqual(family["version"], current_version)
                self.assertEqual(family["distribution"], distribution)
                for name in selected | {f"{distribution}-py"}:
                    self.assertIn((name, current_version), locked)
                notes = workflow.render_release_notes(changelog, tag)
                for section in ("Highlights", "Added", "Fixed", "Compatibility", "Contributors"):
                    self.assertIn(f"### {section}", notes)
                self.assertIn("https://github.com/tensorbee/rdocx/pull/269", notes)
                self.assertIn("@changjoon-park", notes)
                self.assertIn("note_reference_source", notes)
                if distribution == "rdocx":
                    for number in (271, 274, 275, 279, 280, 286, 287, 290, 293):
                        self.assertIn(f"https://github.com/tensorbee/rdocx/pull/{number}", notes)
                    for number in (270, 272, 273, 276, 277, 278, 282, 283, 284, 285, 288, 289, 291, 292):
                        self.assertIn(f"https://github.com/tensorbee/rdocx/issues/{number}", notes)
                    self.assertIn("@hadim", notes)
                    self.assertIn("@pedroassumpcao", notes)
                    self.assertIn("210 of 223", notes)
                    self.assertIn("F-X192", notes)
                    self.assertIn("hardened equivalent", notes)
                else:
                    self.assertNotIn("https://github.com/tensorbee/rdocx/pull/293", notes)
                    self.assertNotIn("https://github.com/tensorbee/rdocx/issues/270", notes)
                self.assertNotIn("https://github.com/tensorbee/rdocx/issues/264", notes)
                self.assertNotIn("https://github.com/tensorbee/rdocx/issues/281", notes)
        for name in ("oxml-py-support", "rdocx-py", "rdocx-wasm", "rpptx-py", "rpptx-wasm"):
            manifest = tomllib.loads((workflow.REPO / "crates" / name / "Cargo.toml").read_text())
            self.assertIs(manifest["package"]["publish"], False)
            carrier = manifest["package"]["version"]
            actual = workspace["workspace"]["package"]["version"] if isinstance(carrier, dict) else carrier
            target = (tomllib.loads((workflow.REPO / "crates/rpptx/Cargo.toml").read_text())["package"]["version"]
                      if name in ("rpptx-py", "rpptx-wasm") else workspace["workspace"]["package"]["version"])
            self.assertEqual(actual, target)
            self.assertIn((name, target), locked)
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assertIn("cargo install wasm-pack --version 0.15.0 --locked", ci)
        self.assertIn(f'"{workspace["workspace"]["package"]["version"]}" "rdocx_wasm"', ci)
        self.assertIn('"0.17.1" "rpptx_wasm"', ci)

    LARGE_DOCUMENT_TEST = (
        "a_thousand_page_document_paginates_and_renders_within_the_declared_limits"
    )

    def yaml_block(self, source: str, header: str) -> str:
        """Return the header line and every line YAML nests under it.

        The block ends at the first later line, other than a blank or comment
        line, indented no deeper than the header. A comment line never ends a
        block, because YAML gives it no structure. A run of comment lines at
        or above the header's indentation directly before that end belongs to
        what follows, so it and anything after it are left out, which keeps
        every block that has no such comment followed by deeper content
        exactly as before.
        """
        lines = source.splitlines()
        matches = [index for index, line in enumerate(lines) if line == header]
        self.assertEqual(len(matches), 1, header)
        start = matches[0]
        indentation = len(header) - len(header.lstrip())
        end = len(lines)
        trailing = None
        for index in range(start + 1, len(lines)):
            line = lines[index]
            stripped = line.strip()
            shallow = stripped and len(line) - len(line.lstrip()) <= indentation
            if shallow and not stripped.startswith("#"):
                end = index
                break
            if shallow and trailing is None:
                trailing = index
            elif stripped and not shallow and not stripped.startswith("#"):
                trailing = None
        if trailing is not None:
            end = trailing
        return "\n".join(lines[start:end]) + "\n"

    def yaml_step(self, job: str, name: str) -> str:
        return self.yaml_block(job, f"      - name: {name}")

    def yaml_direct_lines(self, block: str, indentation: int) -> tuple[str, ...]:
        return tuple(
            line.strip().split(" #", 1)[0].rstrip()
            for line in block.splitlines()[1:]
            if line.strip()
            and not line.lstrip().startswith("#")
            and len(line) - len(line.lstrip()) == indentation
        )

    def operative_lines(self, block: str) -> tuple[str, ...]:
        return tuple(
            line.strip().split(" #", 1)[0].rstrip()
            for line in block.splitlines()
            if line.strip() and not line.lstrip().startswith("#")
        )

    def yaml_mapping_key_count(self, source: str, key: str) -> int:
        count = 0
        for line in source.splitlines():
            stripped = line.strip().split(" #", 1)[0].rstrip()
            if not stripped or stripped.startswith("#") or ":" not in stripped:
                continue
            candidate = stripped.split(":", 1)[0].strip().strip("'\"").strip()
            if candidate == key:
                count += 1
        return count

    def yaml_steps(self, job: str) -> tuple[str, ...]:
        steps = self.yaml_block(job, "    steps:")
        lines = steps.splitlines()[1:]
        starts = tuple(
            index
            for index, line in enumerate(lines)
            if line.strip().startswith("- ")
            and not line.lstrip().startswith("#")
            and len(line) - len(line.lstrip()) == 6
        )
        self.assertTrue(starts)
        return tuple(
            "\n".join(lines[start:end]) + "\n"
            for start, end in zip(starts, starts[1:] + (len(lines),))
        )

    def yaml_step_identity(self, step: str, position: int) -> str:
        header = self.operative_lines(step)[0]
        if header.startswith("- name: "):
            return header.removeprefix("- name: ")
        if header.startswith("- id: "):
            return "id:" + header.removeprefix("- id: ")
        return f"step:{position}"

    def yaml_step_actions(self, step: str) -> tuple[str, ...]:
        actions = []
        for line in step.splitlines():
            indentation = len(line) - len(line.lstrip())
            stripped = line.strip()
            if indentation == 6 and stripped.startswith("- uses: "):
                value = stripped.removeprefix("- uses: ")
            elif indentation == 8 and stripped.startswith("uses: "):
                value = stripped.removeprefix("uses: ")
            else:
                continue
            actions.append(value.split(" #", 1)[0].rstrip())
        return tuple(actions)

    def yaml_run_lines(self, step: str) -> tuple[str, ...]:
        run = self.yaml_block(step, "        run: |")
        return self.operative_lines(run)[1:]

    def yaml_run_script(self, step: str) -> str:
        run = self.yaml_block(step, "        run: |")
        return "\n".join(
            line[10:] if line.startswith(" " * 10) else line
            for line in run.splitlines()[1:]
        )

    def ci_filters(self, ci: str) -> dict[str, tuple[str, ...]]:
        changes = self.yaml_block(ci, "  changes:")
        step = next(
            step
            for step in self.yaml_steps(changes)
            if "dorny/paths-filter@" in step
        )
        filters = self.yaml_block(step, "          filters: |")
        parsed: dict[str, list[str]] = {}
        current = ""
        for line in filters.splitlines()[1:]:
            indentation = len(line) - len(line.lstrip())
            stripped = line.strip()
            if indentation == 12 and stripped.endswith(":"):
                current = stripped[:-1]
                parsed[current] = []
            elif indentation == 14 and stripped.startswith("- "):
                self.assertTrue(current)
                parsed[current].append(stripped[2:].strip("'\""))
        return {name: tuple(paths) for name, paths in parsed.items()}

    def ci_filter_matches(self, patterns: tuple[str, ...], path: str) -> bool:
        return any(fnmatch.fnmatchcase(path, pattern) for pattern in patterns)

    def assert_native_ci_optimization(self, ci: str) -> None:
        expected = (
            'CARGO_PROFILE_DEV_OPT_LEVEL: "1"',
            'CARGO_PROFILE_DEV_DEBUG_ASSERTIONS: "true"',
            'CARGO_PROFILE_DEV_OVERFLOW_CHECKS: "true"',
        )
        for name in ("test", "msrv"):
            job = self.yaml_block(ci, f"  {name}:")
            environment = self.yaml_block(job, "    env:")
            self.assertEqual(self.yaml_direct_lines(environment, 6), expected)
        binding = self.yaml_block(ci, "  python-bindings:")
        self.assertEqual(
            self.yaml_direct_lines(self.yaml_block(binding, "    env:"), 6),
            tuple(line.replace('LEVEL: "1"', 'LEVEL: "2"') for line in expected),
        )
        root_environment = self.yaml_block(ci, "env:")
        self.assertNotIn("CARGO_PROFILE_DEV", root_environment)

    def test_native_ci_optimization_preserves_debug_checks_and_binding_profile(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_native_ci_optimization(ci)
        for job_name in ("test", "msrv", "python-bindings"):
            job = self.yaml_block(ci, f"  {job_name}:")
            for key, replacement in (
                ("OPT_LEVEL", '"0"'),
                ("DEBUG_ASSERTIONS", '"false"'),
                ("OVERFLOW_CHECKS", '"false"'),
            ):
                old = next(line for line in job.splitlines() if f"CARGO_PROFILE_DEV_{key}:" in line)
                altered = old.split(":", 1)[0] + ": " + replacement
                for changed in (job.replace(old, altered), job.replace(old + "\n", "")):
                    with self.subTest(job=job_name, key=key, mutation=changed):
                        with self.assertRaises(AssertionError):
                            self.assert_native_ci_optimization(ci.replace(job, changed, 1))

    def assert_presentation_renderer_routes(self, ci: str) -> None:
        patterns = self.ci_filters(ci)["presentation_fidelity"]
        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        workspace_dependencies = workspace["workspace"]["dependencies"]
        packages = {}
        for manifest in (workflow.REPO / "crates").glob("*/Cargo.toml"):
            data = tomllib.loads(manifest.read_text())
            packages[data["package"]["name"]] = (manifest, data)
        pending = ["rpptx"]
        closure = set()
        while pending:
            name = pending.pop()
            if name in closure:
                continue
            closure.add(name)
            manifest, data = packages[name]
            self.assertTrue(self.ci_filter_matches(patterns, str(manifest.parent.relative_to(workflow.REPO) / "src/lib.rs")), name)
            sections = [data, *data.get("target", {}).values()]
            for section in sections:
                for kind in ("dependencies", "dev-dependencies", "build-dependencies"):
                    for alias, settings in section.get(kind, {}).items():
                        if isinstance(settings, dict) and settings.get("workspace"):
                            settings = workspace_dependencies[alias]
                        dependency = settings.get("package", alias) if isinstance(settings, dict) else alias
                        if dependency in packages:
                            pending.append(dependency)
        for required in (
            ".github/workflows/ci.yml", ".cargo/config.toml", "Cargo.toml",
            "Cargo.lock", "rust-toolchain.toml", "crates/rpptx/examples/render_deck.rs",
            "scripts/fetch_pptx_corpus.py", "scripts/pptx-corpus-manifest.tsv",
            "scripts/install_pinned_libreoffice.py", "scripts/install_pinned_poppler.py",
            "scripts/pptx_ssim_harness.py", "scripts/golden_png_harness.py",
        ):
            self.assertTrue(self.ci_filter_matches(patterns, required), required)
        for name, (manifest, _) in packages.items():
            if name not in closure:
                path = str(manifest.parent.relative_to(workflow.REPO) / "src/lib.rs")
                self.assertFalse(self.ci_filter_matches(patterns, path), path)
        self.assertFalse(self.ci_filter_matches(patterns, "docs/hld/00-vision.md"))

    def test_presentation_fidelity_routes_the_renderer_dependency_closure(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_presentation_renderer_routes(ci)
        filter_block = ci.split("            presentation_fidelity:\n", 1)[1].split("            word_fidelity:", 1)[0]
        for line in filter_block.splitlines(keepends=True):
            if not line.strip().startswith("- "):
                continue
            with self.subTest(missing=line.strip()):
                changed = ci.replace(filter_block, filter_block.replace(line, "", 1), 1)
                with self.assertRaises(AssertionError):
                    self.assert_presentation_renderer_routes(changed)
        for broad in ("crates/**", "crates/oxml-*/**", "crates/rpptx*/**"):
            changed = ci.replace(filter_block, filter_block + f"              - '{broad}'\n", 1)
            with self.subTest(broad=broad):
                with self.assertRaises(AssertionError):
                    self.assert_presentation_renderer_routes(changed)

    def ci_gate_environment(
        self,
        *,
        selected: dict[str, bool],
        results: dict[str, str],
        event_name: str = "pull_request",
        changes_result: str = "success",
    ) -> dict[str, str]:
        environment = os.environ.copy()
        environment.update(
            {
                "SEMVER_REQUIRED": "false",
                "SEMVER_LINUX": "skipped",
                "SEMVER_MACOS": "skipped",
                "SEMVER_WINDOWS": "skipped",
                "SEMVER_SIGN": "skipped",
                "OWNER_MODE": "false",
                "OWNER_RESULT": "skipped",
                "F283_REQUESTED": "false",
                "F283_RESULT": "skipped",
                "F285_REQUESTED": "false",
                "F285_RESULT": "skipped",
                "SPRINT_PUBLICATION_REQUIRED": "false",
                "SPRINT_PUBLICATION_RESULT": "skipped",
                "EVENT_NAME": event_name,
                "CHANGES_RESULT": changes_result,
                **{f"{key}_RESULT": "success" for key in self.F332_UNFILTERED},
            }
        )
        for job in (
            "test",
            "msrv",
            "wasm",
            "python_bindings",
            "presentation_fidelity",
            "word_fidelity",
            "hash_harness",
            "supply_chain",
            "prose",
        ):
            key = job.upper()
            environment[f"{key}_SELECTED"] = str(selected.get(job, False)).lower()
            environment[f"{key}_RESULT"] = results.get(job, "skipped")
        return environment

    def assert_no_success_short_circuit(self, lines: tuple[str, ...]) -> None:
        for line in lines:
            tokens = tuple(
                token.strip("'\"()")
                for token in line.replace(";", " ")
                .replace("&&", " ")
                .replace("||", " ")
                .split()
            )
            self.assertNotIn("true", tokens, line)
            for index, token in enumerate(tokens[:-1]):
                self.assertFalse(
                    token in ("exit", "return") and tokens[index + 1] == "0",
                    line,
                )

    def test_each_filtered_ci_job_has_a_must_trigger_and_must_not_trigger_path(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        filters = self.ci_filters(ci)
        cases = {
            "test": ("crates/rdocx/src/lib.rs", "docs/hld/00-vision.md"),
            "msrv": ("crates/oxml-core/src/lib.rs", "docs/hld/00-vision.md"),
            "wasm": ("crates/rdocx-wasm/src/lib.rs", "docs/hld/00-vision.md"),
            "python_bindings": (
                "crates/rdocx-py/pyproject.toml",
                "docs/hld/00-vision.md",
            ),
            "presentation_fidelity": (
                "scripts/pptx-corpus-manifest.tsv",
                "docs/hld/00-vision.md",
            ),
            "word_fidelity": (
                "scripts/docx_ssim_harness.py",
                "docs/hld/00-vision.md",
            ),
            "hash_harness": (
                "scripts/hash_baseline.json",
                "docs/hld/00-vision.md",
            ),
            "supply_chain": ("Cargo.lock", "docs/hld/00-vision.md"),
            "prose": ("docs/hld/00-vision.md", "crates/rdocx/src/lib.rs"),
        }
        self.assertEqual(set(filters), set(cases))
        for job, (must_trigger, must_not_trigger) in cases.items():
            with self.subTest(job=job, path=must_trigger):
                self.assertTrue(self.ci_filter_matches(filters[job], must_trigger))
                self.assertTrue(
                    self.ci_filter_matches(
                        filters[job], ".github/workflows/ci.yml"
                    )
                )
            with self.subTest(job=job, path=must_not_trigger):
                self.assertFalse(
                    self.ci_filter_matches(filters[job], must_not_trigger)
                )
            narrowed = tuple(
                pattern
                for pattern in filters[job]
                if not fnmatch.fnmatchcase(must_trigger, pattern)
            )
            with self.subTest(job=job, mutation="narrowed"):
                self.assertFalse(self.ci_filter_matches(narrowed, must_trigger))

        changes = self.yaml_block(ci, "  changes:")
        permissions = self.yaml_block(changes, "    permissions:")
        self.assertEqual(
            self.yaml_direct_lines(permissions, 6),
            ("contents: read", "pull-requests: read"),
        )
        self.assertEqual(self.yaml_mapping_key_count(ci, "pull-requests"), 1)
        path_filter_step = next(
            step
            for step in self.yaml_steps(changes)
            if "dorny/paths-filter@" in step
        )
        self.assertEqual(
            self.yaml_step_actions(path_filter_step),
            (
                "dorny/paths-filter@"
                "ceb8a2b8f2d89434be7ff52d3de7ec3738c5cc9d",
            ),
        )

    def test_epubcheck_ci_gate_pins_artifact_and_invokes_exact_oracle(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        test_job = self.yaml_block(ci, "  test:")
        install = self.yaml_step(test_job, "Install pinned EPUBCheck 5.3.0")
        gate = self.yaml_step(test_job, "Run pinned EPUBCheck gate")
        self.assertIn(
            "https://github.com/w3c/epubcheck/releases/download/v5.3.0/"
            "epubcheck-5.3.0.zip",
            install,
        )
        self.assertIn(
            "6c07e68584b2e2ce2f89fe06e1246dfead3eb36b46b340e7d93524f29dcff6c5",
            install,
        )
        self.assertIn(
            "f7f96617c929371821609b88c8484d6dc9f24fe916499863c46094c5fb778a65",
            install,
        )
        self.assertIn("EPUBCHECK_JAR=$jar", install)
        self.assertIn(
            "epubcheck_5_3_0_accepts_the_source_built_publication", gate
        )
        self.assertIn("--ignored --nocapture", gate)
        self.assertNotIn("continue-on-error", install + gate)

    def test_large_document_ci_gate_is_exact_release_ignored_and_single_threaded(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_large_document_ci_gate(ci)

    def assert_large_document_ci_gate(self, ci: str) -> None:
        test_job = self.yaml_block(ci, "  test:")
        gate = self.yaml_step(test_job, "Run thousand-page performance gate")
        self.assertEqual(
            self.operative_lines(gate),
            (
                "- name: Run thousand-page performance gate",
                "run: >-",
                "cargo test --locked --release -p rdocx",
                "--test regression_test",
                self.LARGE_DOCUMENT_TEST,
                "-- --ignored --exact --test-threads=1 --nocapture",
            ),
        )

    def test_large_document_ci_gate_rejects_weakened_invocations(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        test_job = self.yaml_block(ci, "  test:")
        gate = self.yaml_step(test_job, "Run thousand-page performance gate")
        mutations = {
            "missing": "",
            "unlocked": gate.replace("--locked ", ""),
            "debug": gate.replace("--release ", ""),
            "not-ignored": gate.replace("--ignored ", ""),
            "not-exact": gate.replace("--exact ", ""),
            "parallel": gate.replace("--test-threads=1", "--test-threads=2"),
            "swallowed": gate.replace(
                "        run: >-\n", "        continue-on-error: true\n        run: >-\n"
            ),
        }
        for name, mutated_gate in mutations.items():
            mutated_ci = ci.replace(gate, mutated_gate, 1)
            self.assertNotEqual(mutated_ci, ci, name)
            with self.subTest(mutation=name), self.assertRaises(AssertionError):
                self.assert_large_document_ci_gate(mutated_ci)

    def test_docs_only_changes_skip_expensive_jobs_and_still_report_the_ci_gate(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        filters = self.ci_filters(ci)
        selected = {
            job
            for job, patterns in filters.items()
            if self.ci_filter_matches(patterns, "docs/hld/12-testing-strategy.md")
        }
        self.assertEqual(selected, {"prose"})

        output_names = {
            line.split(":", 1)[0]
            for line in self.yaml_direct_lines(
                self.yaml_block(
                    self.yaml_block(ci, "  changes:"), "    outputs:"
                ),
                6,
            )
        }
        self.assertEqual(output_names, set(filters))
        for job_name in (
            "test",
            "msrv",
            "wasm",
            "python-bindings",
            "presentation-fidelity",
            "word-fidelity",
            "hash-harness",
            "prose",
        ):
            job = self.yaml_block(ci, f"  {job_name}:")
            output = job_name.replace("-", "_")
            direct = self.yaml_direct_lines(job, 4)
            self.assertIn("needs: changes", direct)
            self.assertIn(
                f"if: needs.changes.outputs.{output} == 'true'", direct
            )
        supply_chain = self.yaml_block(ci, "  supply-chain:")
        self.assertIn("needs: changes", self.yaml_direct_lines(supply_chain, 4))
        self.assertIn("github.event_name == 'schedule'", supply_chain)
        self.assertIn("needs.changes.outputs.supply_chain == 'true'", supply_chain)

        ci_gate = self.yaml_block(ci, "  ci-gate:")
        self.assertIn("name: CI gate", self.yaml_direct_lines(ci_gate, 4))
        self.assertIn("if: always()", self.yaml_direct_lines(ci_gate, 4))

    def test_f283_optional_aggregate_requires_requested_success_or_unrequested_skip(self):
        ci = (workflow.REPO / '.github/workflows/ci.yml').read_text()
        script = self.yaml_run_script(self.yaml_step(self.yaml_block(ci, '  ci-gate:'), 'Validate filtered jobs'))
        for requested in (False, True):
            for result in ('success', 'failure', 'cancelled', 'skipped', '', None):
                with self.subTest(requested=requested, result=result):
                    env = self.ci_gate_environment(selected={}, results={}, event_name='workflow_dispatch')
                    env['F283_REQUESTED'] = str(requested).lower()
                    if result is None:
                        env.pop('F283_RESULT')
                    else:
                        env['F283_RESULT'] = result
                    child = subprocess.run(['bash', '-eu', '-o', 'pipefail', '-c', script], env=env, capture_output=True)
                    expected = requested and result == 'success' or not requested and result == 'skipped'
                    self.assertEqual(child.returncode == 0, expected)

    def test_f283_success_keeps_normal_native_signer_and_owner_checks(self):
        ci = (workflow.REPO / '.github/workflows/ci.yml').read_text()
        script = self.yaml_run_script(self.yaml_step(self.yaml_block(ci, '  ci-gate:'), 'Validate filtered jobs'))
        def run(env):
            return subprocess.run(['bash', '-eu', '-o', 'pipefail', '-c', script], env=env, capture_output=True).returncode
        env = self.ci_gate_environment(selected={}, results={}, event_name='workflow_dispatch')
        env.update(F283_REQUESTED='true', F283_RESULT='success', SEMVER_REQUIRED='true')
        for key in ('SEMVER_LINUX', 'SEMVER_MACOS', 'SEMVER_WINDOWS', 'SEMVER_SIGN'):
            env[key] = 'success'
        self.assertEqual(run(env), 0)
        for key in ('SEMVER_LINUX', 'SEMVER_MACOS', 'SEMVER_WINDOWS', 'SEMVER_SIGN', 'CHANGES_RESULT'):
            with self.subTest(normal_check=key):
                self.assertNotEqual(run(dict(env, **{key: 'failure'})), 0)
        self.assertNotEqual(run(dict(env, TEST_SELECTED='true', TEST_RESULT='failure')), 0)
        self.assertNotEqual(run(dict(env, F285_REQUESTED='true', F285_RESULT='success')), 0)
        owner = self.ci_gate_environment(selected={}, results={}, changes_result='skipped', event_name='workflow_dispatch')
        owner.update(OWNER_MODE='true', OWNER_RESULT='success')
        for key in ('NO_DEFAULT_FEATURES', 'RELEASE_REGRESSIONS', 'CLIPPY', 'FMT', 'DOC', 'PACKAGE_OXML_LAYOUT'):
            owner[key + '_RESULT'] = 'skipped'
        self.assertEqual(run(owner), 0)
        self.assertNotEqual(run(dict(owner, OWNER_RESULT='failure')), 0)
        for result in ('success', 'failure', 'cancelled', 'skipped', ''):
            with self.subTest(conflicting_modes_result=result):
                self.assertNotEqual(run(dict(owner, F283_REQUESTED='true', F283_RESULT=result)), 0)
                self.assertNotEqual(run(dict(owner, F285_REQUESTED='true', F285_RESULT=result)), 0)

    def test_f283_optional_job_is_an_unconditional_gate_dependency(self):
        ci = (workflow.REPO / '.github/workflows/ci.yml').read_text()
        gate = self.yaml_block(ci, '  ci-gate:')
        self.assertIn('if: always()', self.yaml_direct_lines(gate, 4))
        self.assertIn('      - f283-linux-release-benchmarks', gate.split('    runs-on:', 1)[0])
        step = self.yaml_step(gate, 'Validate filtered jobs')
        self.assertIn("F283_REQUESTED: ${{ github.event_name == 'workflow_dispatch' && inputs.f283_benchmark == true }}", step)
        self.assertIn("F283_RESULT: ${{ needs['f283-linux-release-benchmarks'].result }}", step)
        job = self.yaml_block(ci, '  f283-linux-release-benchmarks:')
        self.assertIn('name: F283 Linux release benchmarks (optional)', job)
        assertion = re.search(r"^\s*assert os.environ\['OWNER_COMPATIBILITY'\] == 'false'.*$", job, re.MULTILINE)
        self.assertIsNotNone(assertion)
        class ConflictingEnvironment:
            environ = {'OWNER_COMPATIBILITY': 'true'}
        with self.assertRaises(AssertionError):
            exec(assertion.group(0).strip(), {'os': ConflictingEnvironment})

    def f283_prepare_dispatch_transfer(self, mutate=None, padding=0):
        inputs_text = json.dumps({'crates/rdocx/src/lib.rs': '0' * 64})
        wheel_text = json.dumps({'kind': 'wheel', 'argv': ['cargo', 'build', '--release', '--locked']})
        cli_text = json.dumps({'kind': 'cli', 'argv': ['cargo', 'build', '--release', '--locked']})
        proof = {'schema': 'f283-root-approved-final-input-v1', 'source_commit': 'b' * 40,
                 'build_mode_source_attestation_accepted': True,
                 'source_manifest': {'sha256': hashlib.sha256(inputs_text.encode()).hexdigest()},
                 'build_receipts': {'wheel': {'sha256': hashlib.sha256(wheel_text.encode()).hexdigest()},
                                    'cli': {'sha256': hashlib.sha256(cli_text.encode()).hexdigest()}}}
        proof_text = json.dumps(proof)
        transfer = {'schema': 'f283-root-transfer-v1', 'producer_run_id': 1234,
                    'wheel_artifact_id': '5678', 'cli_artifact_id': 9012,
                    'proof_json': proof_text, 'proof_sha256': hashlib.sha256(proof_text.encode()).hexdigest(),
                    'source_inputs_json': inputs_text, 'wheel_build_receipt_json': wheel_text,
                    'cli_build_receipt_json': cli_text}
        if mutate:
            mutate(transfer)
        text = json.dumps(transfer, separators=(', ', ': '))
        if padding:
            text = text.replace(': ', ': ' + ' ' * padding, 1)
        return text

    def f283_prepare_dispatch(self, directory, transfer_text, *extra, output='request.json'):
        path = directory / 'transfer.json'
        path.write_text(transfer_text)
        arguments = [sys.executable, '-I', '-B', str(workflow.REPO / 'scripts/benchmark_f283.py'),
                     '--prepare-dispatch', '--transfer', str(path),
                     '--transfer-sha256', hashlib.sha256(path.read_bytes()).hexdigest(),
                     '--source-ref', 'refs/heads/sprint/s96', '--workflow-sha', 'c' * 40,
                     '--output', str(directory / output), *extra]
        return subprocess.run(arguments, capture_output=True, text=True, cwd=workflow.REPO)

    def test_f283_prepare_dispatch_writes_exact_local_request(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            transfer_text = self.f283_prepare_dispatch_transfer()
            child = self.f283_prepare_dispatch(root, transfer_text)
            self.assertEqual(child.returncode, 0, child.stderr)
            request_path = root / 'request.json'
            payload = request_path.read_bytes()
            request = json.loads(payload)
            self.assertEqual(request, {'ref': 'sprint/s96', 'inputs': {
                'owner_compatibility': False, 'source_sha': 'b' * 40,
                'source_ref': 'refs/heads/sprint/s96', 'workflow_sha': 'c' * 40,
                'runner_label': 'ubuntu-24.04',
                'config_sha': hashlib.sha256(transfer_text.encode()).hexdigest(),
                'f283_benchmark': True, 'f283_approval_bundle': transfer_text}})
            self.assertTrue(payload.endswith(b'\n'))
            payload.decode('ascii')
            self.assertIn(str(request_path), child.stdout)
            self.assertIn(str(len(payload)) + ' bytes', child.stdout)
            self.assertIn(hashlib.sha256(payload).hexdigest(), child.stdout)
            self.assertNotIn('proof_json', child.stdout)
            self.assertNotIn(transfer_text, child.stdout)
            self.assertNotEqual(self.f283_prepare_dispatch(root, transfer_text).returncode, 0)
            self.assertEqual(request_path.read_bytes(), payload)

    def test_f283_prepare_dispatch_refuses_invalid_contracts_without_output(self):
        def set_proof(transfer, proof):
            text = json.dumps(proof)
            transfer['proof_json'] = text
            transfer['proof_sha256'] = hashlib.sha256(text.encode()).hexdigest()

        def refusal(name, mutate=None, raw=None):
            with self.subTest(name=name):
                with tempfile.TemporaryDirectory() as directory:
                    root = Path(directory)
                    text = raw if raw is not None else self.f283_prepare_dispatch_transfer(mutate=mutate)
                    self.assertNotEqual(self.f283_prepare_dispatch(root, text).returncode, 0)
                    self.assertFalse((root / 'request.json').exists())
                    self.assertFalse((root / 'request.json.partial').exists())
        refusal('malformed_transfer', raw='{not json')
        refusal('wrong_schema', lambda t: t.update(schema='f283-root-transfer-v2'))
        refusal('missing_schema', lambda t: t.pop('schema'))
        for name, value in [('bool_id', True), ('zero_id', 0), ('negative_id', -5), ('float_id', 1.5)]:
            refusal(name, lambda t, value=value: t.update(producer_run_id=value))
        refusal('proof_sha_mismatch', lambda t: t.update(proof_sha256='0' * 64))
        refusal('missing_proof_text', lambda t: t.pop('proof_json'))
        refusal('malformed_proof', lambda t: t.update(proof_json='{broken',
                                                       proof_sha256=hashlib.sha256(b'{broken').hexdigest()))
        refusal('wrong_proof_schema', lambda t: set_proof(t, {**json.loads(t['proof_json']), 'schema': 'other'}))
        refusal('uppercase_source_commit', lambda t: set_proof(t, {**json.loads(t['proof_json']), 'source_commit': 'B' * 40}))
        refusal('short_source_commit', lambda t: set_proof(t, {**json.loads(t['proof_json']), 'source_commit': 'b' * 39}))
        refusal('attestation_pending', lambda t: set_proof(t, {**json.loads(t['proof_json']), 'build_mode_source_attestation_accepted': False}))
        refusal('string_attestation', lambda t: set_proof(t, {**json.loads(t['proof_json']), 'build_mode_source_attestation_accepted': 'true'}))
        refusal('missing_source_manifest', lambda t: set_proof(t, {key: value for key, value in json.loads(t['proof_json']).items()
                                                                   if key != 'source_manifest'}))
        refusal('receipt_identity_mismatch', lambda t: t.update(wheel_build_receipt_json=json.dumps({'kind': 'other'})))
        refusal('missing_receipt_text', lambda t: t.pop('cli_build_receipt_json'))
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            text = self.f283_prepare_dispatch_transfer()
            for name, source_ref in [('plain_branch_ref', 'sprint/s96'), ('empty_branch_ref', 'refs/heads/')]:
                with self.subTest(name=name):
                    self.assertNotEqual(self.f283_prepare_dispatch(root, text, '--source-ref', source_ref).returncode, 0)
                    self.assertFalse((root / 'request.json').exists())
            for name, workflow_sha in [('uppercase_workflow_sha', 'C' * 40), ('short_workflow_sha', 'c' * 39)]:
                with self.subTest(name=name):
                    self.assertNotEqual(self.f283_prepare_dispatch(root, text, '--workflow-sha', workflow_sha).returncode, 0)
                    self.assertFalse((root / 'request.json').exists())
            for name, extra in [('invalid_transfer_sha_option', ('--transfer-sha256', 'x')),
                                ('execution_proof_conflict', ('--proof', 'p', '--proof-sha256', '0' * 64)),
                                ('execution_case_conflict', ('--case', '1'))]:
                with self.subTest(name=name):
                    self.assertNotEqual(self.f283_prepare_dispatch(root, text, *extra).returncode, 0)
                    self.assertFalse((root / 'request.json').exists())
            (root / 'request.json.partial').write_bytes(b'prior-partial-bytes')
            self.assertNotEqual(self.f283_prepare_dispatch(root, text).returncode, 0)
            self.assertEqual((root / 'request.json.partial').read_bytes(), b'prior-partial-bytes')
            self.assertFalse((root / 'request.json').exists())

    def test_f283_self_test_refuses_preparation_options(self):
        completed = subprocess.run([sys.executable, '-I', '-B', str(workflow.REPO / 'scripts/benchmark_f283.py'),
                                    '--self-test', '--transfer', 't', '--output', 'o'],
                                   capture_output=True, text=True, cwd=workflow.REPO)
        self.assertNotEqual(completed.returncode, 0)

    def test_f283_prepare_dispatch_enforces_complete_request_byte_bound(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            base = self.f283_prepare_dispatch(root, self.f283_prepare_dispatch_transfer())
            self.assertEqual(base.returncode, 0, base.stderr)
            size = len((root / 'request.json').read_bytes())
            (root / 'request.json').unlink()
            at_bound = self.f283_prepare_dispatch(root, self.f283_prepare_dispatch_transfer(padding=65535 - size))
            self.assertEqual(at_bound.returncode, 0, at_bound.stderr)
            self.assertEqual(len((root / 'request.json').read_bytes()), 65535)
            (root / 'request.json').unlink()
            above = self.f283_prepare_dispatch(root, self.f283_prepare_dispatch_transfer(padding=65536 - size))
            self.assertNotEqual(above.returncode, 0)
            self.assertFalse((root / 'request.json').exists())
            self.assertFalse((root / 'request.json.partial').exists())

    def test_f285_hosted_offline_admits_only_missing_locked_cache_diagnostics(self):
        from scripts import benchmark_f283
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory).resolve()
            (source / 'crates/oxml-core').mkdir(parents=True)
            (source / 'crates/oxml-core/Cargo.toml').write_text('[package]\n')
            registry = 'registry+https://github.com/rust-lang/crates.io-index'
            lock = [{'name': 'oxml-core', 'version': '0.15.0'},
                    {'name': 'quick-xml', 'version': '0.39.2', 'source': registry}]
            member = source / 'crates/oxml-core'
            cold = ('error: no matching package named `quick-xml` found\n'
                    'location searched: crates.io index\n'
                    f'required by package `oxml-core v0.15.0 ({member})`\n'
                    'note: offline mode (via `--offline`) can sometimes cause surprising resolution failures\n'
                    'help: if this error is too confusing you may wish to retry without `--offline`')
            warm = ('error: failed to download `quick-xml v0.39.2`\n\nCaused by:\n'
                    '  attempting to make an HTTP request, but --offline was specified')
            admitted = {'cold runner without a cached index': cold, 'cached index without the archive': warm}
            for label, diagnostic in admitted.items():
                with self.subTest(admitted=label):
                    self.assertTrue(benchmark_f283.hosted_missing_cache(diagnostic, lock, source))
            refused = {
                'unlocked package name': cold.replace('`quick-xml`', '`serde`'),
                'unlocked archive version': warm.replace('v0.39.2', 'v0.39.3'),
                'workspace member as missing package': cold.replace('`quick-xml`', '`oxml-core`'),
                'requirer is not a locked member': cold.replace('oxml-core v0.15.0', 'oxml-core v0.14.0'),
                'requirer outside the source': cold.replace(str(member), '/elsewhere/crates/oxml-core'),
                'requirer without a manifest': cold.replace(str(member), str(source / 'crates/missing')),
                'other registry searched': cold.replace('crates.io index', 'my-registry index'),
                'extra trailing error': cold + '\nerror: could not compile',
                'yanked selection failure': ('error: failed to select a version for the requirement `serde = "^1.0.220"`\n'
                                             'version 1.0.229 is yanked'),
                'network failure': 'error: failed to download from `https://static.crates.io/crates/quick-xml/0.39.2/download`',
                'empty': '',
            }
            for label, diagnostic in refused.items():
                with self.subTest(refused=label):
                    self.assertFalse(benchmark_f283.hosted_missing_cache(diagnostic, lock, source))

    def test_semver_windows_path_matcher_accepts_verbatim_and_mixed_case_forms(self):
        target = 'x86_64-pc-windows-msvc'
        plain = r'D:\a\rdocx\rdocx\crates\rdocx-opc'
        verbatim = r'\\?\D:\a\rdocx\rdocx\crates\rdocx-opc'
        mixed = 'd:/a/rdocx/rdocx/crates/rdocx-opc'
        unc_plain = r'\\server\share\rdocx\crates\rdocx-opc'
        unc_verbatim = r'\\?\UNC\server\share\rdocx\crates\rdocx-opc'
        self.assertEqual(workflow._semver_path(verbatim, target), workflow._semver_path(plain, target))
        self.assertEqual(workflow._semver_path(mixed, target), workflow._semver_path(plain, target))
        self.assertEqual(workflow._semver_path(unc_verbatim, target), workflow._semver_path(unc_plain, target))
        self.assertEqual(workflow._semver_canonical_path(verbatim, target), workflow._semver_canonical_path(mixed, target))
        self.assertNotEqual(
            workflow._semver_canonical_path(verbatim, target),
            workflow._semver_canonical_path(r'D:\a\rdocx\rdocx\crates\oxml-opc', target),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            project = root / 'target' / 'semver-checks' / 'slug-1'
            doc_dir = project / 'target' / target / 'doc'
            doc_dir.mkdir(parents=True)
            row_dir = root / 'row'
            row_dir.mkdir()
            (project / 'Cargo.toml').write_text(
                '[package]\nname = "placeholder"\n[workspace]\n'
                '[dependencies]\nrdocx-opc = { path = ' + json.dumps(verbatim) + ' }\n',
                encoding='utf-8',
            )
            (project / 'Cargo.lock').write_text('[[package]]\nname = "rdocx-opc"\nversion = "0.17.0"\n', encoding='utf-8')
            (project / 'lib.rs').write_text('pub use rdocx_opc::*;\n', encoding='utf-8')
            (doc_dir / 'rdocx_opc.json').write_text(
                json.dumps({'crate_version': '0.17.0', 'index': {'0': {'name': 'rdocx_opc'}}, 'root': 0, 'format_version': 55}),
                encoding='utf-8',
            )
            win_project = r'D:\a\rdocx\rdocx\target\semver-checks\slug-1'
            win_target = r'\\?\D:\a\rdocx\rdocx\target\semver-checks\slug-1\target'
            metadata = {
                'target_directory': str(project / 'target'),
                'packages': [{
                    'id': 'subject-id',
                    'name': 'rdocx-opc',
                    'version': '0.17.0',
                    'source': None,
                    'manifest_path': verbatim + r'\Cargo.toml',
                    'targets': [{'name': 'rdocx_opc', 'kind': ['lib']}],
                    'features': {},
                }],
                'resolve': {'nodes': [{'id': 'subject-id', 'features': []}]},
            }
            (row_dir / 'current-metadata.stdout').write_text(json.dumps(metadata), encoding='utf-8')
            (row_dir / 'current-metadata.process.json').write_text(json.dumps({'exit': 0}), encoding='utf-8')
            common = {'target': target, 'rust': {'cargo': {'path': 'cargo'}}, 'env': {}}
            with patch.object(workflow, '_semver_metadata', return_value=metadata):
                with patch.object(
                    workflow,
                    '_semver_canonical_path',
                    side_effect=lambda value, tgt: workflow._semver_path(
                        win_project if Path(str(value)) == project.resolve()
                        else win_target if Path(str(value)) == (project / 'target').resolve()
                        else win_target + '\\' + target + '\\doc\\rdocx_opc.json'
                        if Path(str(value)) == (doc_dir / 'rdocx_opc.json').resolve()
                        else value,
                        tgt,
                    ),
                ):
                    side = workflow._semver_generated_side(
                        plain, root / 'target', 'rdocx-opc', '0.17.0', 'default', common, row_dir, 'current', {}
                    )
            self.assertEqual(side['library'], 'rdocx_opc')
            self.assertEqual(side['subject_package_id'], 'subject-id')
            self.assertEqual(workflow._semver_path(side['source_root'], target), workflow._semver_path(plain, target))
            failed_dir = root / 'failed-row'
            failed_dir.mkdir()
            workflow._semver_preserve_failed_generated(
                [('current', plain, root / 'target')],
                failed_dir,
                target,
                ValueError('synthetic failure'),
            )
            retained = json.loads((failed_dir / 'failed-retention.json').read_text(encoding='utf-8'))
            self.assertEqual(
                sorted(item['path'] for item in retained['files']),
                [
                    'failed/current/slug-1/Cargo.lock',
                    'failed/current/slug-1/Cargo.toml',
                    'failed/current/slug-1/doc/rdocx_opc.json',
                    'failed/current/slug-1/lib.rs',
                ],
            )

    def test_publication_dry_run_checker_reads_tmp_crate_and_records_mismatch(self):
        ci = (workflow.REPO / '.github/workflows/ci.yml').read_text(encoding='utf-8')
        job = self.yaml_block(ci, '  sprint-publication-dry-run:')
        step = next(s for s in self.yaml_steps(job) if 'Verify and retain the exact workspace packaging dry run' in s)
        script = self.yaml_run_script(step)
        self.assertIn('archives = base / "target/package/tmp-crate"', script)
        marker = "python -I -B - <<'PYTHON'\n"
        start = script.index(marker) + len(marker)
        end = script.index('\nPYTHON', start)
        code = textwrap.dedent(script[start:end])
        namespace = {}
        exec(compile(code, 'ci-publication-dry-run', 'exec'), namespace)
        exact_archives = namespace['exact_archives']
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory)
            tmp_crate = base / 'target' / 'package' / 'tmp-crate'
            tmp_crate.mkdir(parents=True)
            evidence = base / 'evidence'
            evidence.mkdir()
            (tmp_crate / 'oxml-core-0.15.0.crate').write_bytes(b'crate-a')
            (tmp_crate / 'rdocx-0.17.0.crate').write_bytes(b'crate-b')
            found = exact_archives(tmp_crate, {'oxml-core-0.15.0.crate': 'oxml-core', 'rdocx-0.17.0.crate': 'rdocx'}, evidence)
            self.assertEqual(sorted(found), ['oxml-core-0.15.0.crate', 'rdocx-0.17.0.crate'])
            recorded = json.loads((evidence / 'ARCHIVES.json').read_text(encoding='utf-8'))
            self.assertEqual(recorded['expected'], ['oxml-core-0.15.0.crate', 'rdocx-0.17.0.crate'])
            self.assertEqual(recorded['found'], ['oxml-core-0.15.0.crate', 'rdocx-0.17.0.crate'])
            self.assertEqual(recorded['package_crate_listing'], ['tmp-crate/oxml-core-0.15.0.crate', 'tmp-crate/rdocx-0.17.0.crate'])
            evidence2 = base / 'evidence2'
            evidence2.mkdir()
            (tmp_crate / 'rdocx-0.17.0.crate').unlink()
            with self.assertRaisesRegex(ValueError, r"missing \['rdocx-0.17.0.crate'\].*unexpected \[\]"):
                exact_archives(
                    tmp_crate, {'oxml-core-0.15.0.crate': 'oxml-core', 'rdocx-0.17.0.crate': 'rdocx'}, evidence2
                )
            failed_record = json.loads((evidence2 / 'ARCHIVES.json').read_text(encoding='utf-8'))
            self.assertEqual(failed_record['found'], ['oxml-core-0.15.0.crate'])
            self.assertEqual(failed_record['expected'], ['oxml-core-0.15.0.crate', 'rdocx-0.17.0.crate'])

        selected_dispatch = namespace['selected_dispatch']
        sha = 'a' * 40
        wsha = 'b' * 40
        push_main = {
            'GITHUB_EVENT_NAME': 'push',
            'GITHUB_REPOSITORY': 'tensorbee/rdocx',
            'PACKAGING_MODE': 'true',
            'GITHUB_SHA': sha,
            'GITHUB_REF': 'refs/heads/main',
            'ACTUAL_WORKFLOW_SHA': wsha,
            'EXPECTED_SHA': '',
            'EXPECTED_REF': '',
            'EXPECTED_WORKFLOW_SHA': '',
        }
        self.assertEqual(selected_dispatch(push_main), (sha, wsha, 'refs/heads/main'))
        for ref in ('refs/heads/main', 'refs/heads/sprint/s96.1', 'refs/heads/sprint/s97'):
            dispatch_env = {
                **push_main,
                'GITHUB_EVENT_NAME': 'workflow_dispatch',
                'GITHUB_REF': ref,
                'EXPECTED_SHA': sha,
                'EXPECTED_REF': ref,
                'EXPECTED_WORKFLOW_SHA': wsha,
            }
            with self.subTest(admitted_dispatch=ref):
                self.assertEqual(selected_dispatch(dispatch_env), (sha, wsha, ref))
        refused_envs = {
            'push on sprint branch': {**push_main, 'GITHUB_REF': 'refs/heads/sprint/s96.1'},
            'pull_request event': {**push_main, 'GITHUB_EVENT_NAME': 'pull_request'},
            'packaging mode false': {**push_main, 'PACKAGING_MODE': 'false'},
            'malformed sha': {**push_main, 'GITHUB_SHA': 'not-a-sha'},
            'mismatched expected sha': {
                **push_main,
                'GITHUB_EVENT_NAME': 'workflow_dispatch',
                'EXPECTED_SHA': 'c' * 40,
                'EXPECTED_REF': 'refs/heads/main',
                'EXPECTED_WORKFLOW_SHA': wsha,
            },
            'dispatch on feature branch': {
                **push_main,
                'GITHUB_EVENT_NAME': 'workflow_dispatch',
                'GITHUB_REF': 'refs/heads/feature/x',
                'EXPECTED_SHA': sha,
                'EXPECTED_REF': 'refs/heads/feature/x',
                'EXPECTED_WORKFLOW_SHA': wsha,
            },
        }
        for label, bad_env in refused_envs.items():
            with self.subTest(refused_dispatch=label), self.assertRaises(ValueError):
                selected_dispatch(bad_env)

    def test_f283_atomic_writer_preserves_prior_partial_and_cleans_own_temp(self):
        from scripts import benchmark_f283
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            prior = root / 'report.json.partial'
            prior.write_bytes(b'prior-partial-bytes')
            with self.assertRaises(FileExistsError):
                benchmark_f283.atomic_bytes(root / 'report.json', b'payload')
            self.assertEqual(prior.read_bytes(), b'prior-partial-bytes')
            self.assertFalse((root / 'report.json').exists())
            with patch.object(benchmark_f283.os, 'link', side_effect=OSError('link refused')):
                with self.assertRaises(OSError):
                    benchmark_f283.atomic_bytes(root / 'other.json', b'payload')
            self.assertFalse((root / 'other.json.partial').exists())
            self.assertFalse((root / 'other.json').exists())
            self.assertEqual(prior.read_bytes(), b'prior-partial-bytes')
            benchmark_f283.atomic_json(root / 'final.json', {'complete': True, 'n': 1})
            self.assertEqual((root / 'final.json').read_bytes(), b'{\n  "complete": true,\n  "n": 1\n}\n')
            self.assertFalse((root / 'final.json.partial').exists())
            self.assertEqual(prior.read_bytes(), b'prior-partial-bytes')
            with self.assertRaises(RuntimeError):
                benchmark_f283.atomic_bytes(root / 'final.json', b'again')
            self.assertEqual((root / 'final.json').read_bytes(), b'{\n  "complete": true,\n  "n": 1\n}\n')

    def test_f283_prepare_dispatch_emits_only_the_hashed_transfer_snapshot(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            changed = self.f283_prepare_dispatch_transfer(mutate=lambda t: t.update(producer_run_id=999))
            earlier_digest = hashlib.sha256(self.f283_prepare_dispatch_transfer().encode()).hexdigest()
            child = self.f283_prepare_dispatch(root, changed, '--transfer-sha256', earlier_digest)
            self.assertNotEqual(child.returncode, 0)
            self.assertIn('File identity mismatch', child.stderr)
            self.assertFalse((root / 'request.json').exists())
            child = self.f283_prepare_dispatch(root, changed)
            self.assertEqual(child.returncode, 0, child.stderr)
            self.assertEqual(json.loads((root / 'request.json').read_text())['inputs']['f283_approval_bundle'], changed)

    def test_f283_prepare_dispatch_emits_bundle_hashing_to_its_config_sha(self):
        from scripts import benchmark_f283
        original = self.f283_prepare_dispatch_transfer()
        changed = self.f283_prepare_dispatch_transfer(mutate=lambda t: t.update(producer_run_id=999))
        digest = hashlib.sha256(original.encode()).hexdigest()

        def emitted_bundle_hashes_to_config_sha(path):
            request = json.loads(path.read_bytes())
            bundle = request['inputs']['f283_approval_bundle']
            return hashlib.sha256(bundle.encode('utf-8')).hexdigest() == request['inputs']['config_sha']

        def two_snapshot_substitution(pending, transfer_key, unpatched_read_bytes, unpatched_open):
            # Controlled counterfactual source, labeled: the identity-check
            # read sees the original transfer and any later payload read sees
            # different valid transfer bytes. Deterministic, with no race,
            # thread or sleep.
            def read_bytes(path_self):
                if str(path_self) == transfer_key:
                    return pending.pop(0) if pending else changed.encode('utf-8')
                return unpatched_read_bytes(path_self)

            def opened(path_self, mode='r', *args, **kwargs):
                if str(path_self) == transfer_key and mode == 'rb':
                    return io.BytesIO(pending.pop(0) if pending else changed.encode('utf-8'))
                return unpatched_open(path_self, mode, *args, **kwargs)
            return read_bytes, opened

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            transfer_path = (root / 'transfer.json').resolve()
            transfer_path.write_text(original)
            transfer_key = str(transfer_path)
            unpatched_read_bytes, unpatched_open = Path.read_bytes, Path.open
            arguments = argparse.Namespace(output=str(root / 'request.json'), transfer=transfer_key,
                                           transfer_sha256=digest, source_ref='refs/heads/sprint/s96',
                                           workflow_sha='c' * 40)
            first_read, later_reads = two_snapshot_substitution([original.encode('utf-8')], transfer_key,
                                                                unpatched_read_bytes, unpatched_open)
            with contextlib.redirect_stdout(io.StringIO()):
                with patch.object(Path, 'read_bytes', first_read), patch.object(Path, 'open', later_reads):
                    self.assertEqual(benchmark_f283.prepare_dispatch(arguments), 0)
            request_path = root / 'request.json'
            self.assertTrue(emitted_bundle_hashes_to_config_sha(request_path))
            self.assertEqual(json.loads(request_path.read_bytes())['inputs']['f283_approval_bundle'], original)

            # Counterfactual replica of the former checked_file-then-read_bytes
            # pattern, labeled as counterfactual and not a historical product
            # RED record: the hash read sees the original transfer and the
            # payload read sees the changed one.
            former_read, former_open = two_snapshot_substitution([original.encode('utf-8')], transfer_key,
                                                                 unpatched_read_bytes, unpatched_open)

            def counterfactual_former_payload_text():
                path = Path(transfer_key)
                if not (path.is_absolute() and path.is_file()):
                    raise RuntimeError('Missing absolute file: ' + str(path))
                with path.open('rb') as stream:
                    if hashlib.file_digest(stream, 'sha256').hexdigest() != digest:
                        raise RuntimeError('File identity mismatch: ' + str(path))
                return path.read_bytes().decode('utf-8')

            with patch.object(Path, 'read_bytes', former_read), patch.object(Path, 'open', former_open):
                former_text = counterfactual_former_payload_text()
            self.assertNotEqual(hashlib.sha256(former_text.encode()).hexdigest(), digest)
            former_output = root / 'former-request.json'
            former_request = {'ref': 'sprint/s96', 'inputs': {
                'owner_compatibility': False,
                'source_sha': json.loads(json.loads(former_text)['proof_json'])['source_commit'],
                'source_ref': 'refs/heads/sprint/s96', 'workflow_sha': 'c' * 40,
                'runner_label': 'ubuntu-24.04', 'config_sha': digest,
                'f283_benchmark': True, 'f283_approval_bundle': former_text}}
            benchmark_f283.atomic_bytes(former_output, (json.dumps(former_request, indent=2, allow_nan=False) + '\n').encode('ascii'))
            self.assertFalse(emitted_bundle_hashes_to_config_sha(former_output))

    def test_ci_gate_rejects_failed_selected_jobs_and_accepts_unselected_skips(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        gate = self.yaml_block(ci, "  ci-gate:")
        needs = {
            line.removeprefix("- ")
            for line in self.operative_lines(self.yaml_block(gate, "    needs:"))[1:]
        }
        filtered_jobs = {
            "test",
            "msrv",
            "wasm",
            "python-bindings",
            "presentation-fidelity",
            "word-fidelity",
            "hash-harness",
            "supply-chain",
            "prose",
        }
        self.assertEqual(needs, filtered_jobs | {"changes", "owner-compatibility", "f283-linux-release-benchmarks", "f285-linux-release-benchmarks", "sprint-publication-dry-run", "no-default-features", "release-regressions", "clippy", "fmt", "doc", "package-oxml-layout", "semver-linux", "semver-macos", "semver-windows", "semver-sign"})
        step = self.yaml_step(gate, "Validate filtered jobs")
        environment = self.yaml_block(step, "        env:")
        self.assertEqual(
            self.yaml_direct_lines(environment, 10),
            self.F332_GATE_ENVIRONMENT,
        )
        script = self.yaml_run_script(step)

        selected = {"test": True}
        results = {"test": "success"}
        completed = subprocess.run(
            ("bash", "-eu", "-o", "pipefail", "-c", script),
            env=self.ci_gate_environment(selected=selected, results=results),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)

        for bad_result in ("failure", "cancelled", "skipped"):
            with self.subTest(selected_result=bad_result):
                completed = subprocess.run(
                    ("bash", "-eu", "-o", "pipefail", "-c", script),
                    env=self.ci_gate_environment(
                        selected=selected,
                        results={"test": bad_result},
                    ),
                    capture_output=True,
                    text=True,
                    check=False,
                )
                self.assertNotEqual(completed.returncode, 0)

        completed = subprocess.run(
            ("bash", "-eu", "-o", "pipefail", "-c", script),
            env=self.ci_gate_environment(
                selected={},
                results={"test": "success"},
            ),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertNotEqual(completed.returncode, 0)

        completed = subprocess.run(
            ("bash", "-eu", "-o", "pipefail", "-c", script),
            env=self.ci_gate_environment(
                selected={},
                results={"supply_chain": "success"},
                event_name="schedule",
                changes_result="skipped",
            ),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)

        completed = subprocess.run(
            ("bash", "-eu", "-o", "pipefail", "-c", script),
            env=self.ci_gate_environment(
                selected={},
                results={},
                changes_result="failure",
            ),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertNotEqual(completed.returncode, 0)

    def assert_pinned_poppler_installer_contract(self, installer: str) -> None:
        self.assertIn('POPLER_VERSION = "26.01.0"', installer)
        self.assertIn(
            'POPLER_SHA256 = "1cb944a4b88847f5fb6551683bc799db59f04990f5d8be07aba2acbf38601089"',
            installer,
        )
        self.assertIn("MAX_DOWNLOAD_BYTES = 8 * 1024 * 1024", installer)
        self.assertIn("MAX_ARCHIVE_MEMBERS = 2_048", installer)
        self.assertIn("MAX_EXTRACTED_BYTES = 64 * 1024 * 1024", installer)
        for tool in ("pdftoppm", "pdfinfo", "pdftotext"):
            self.assertIn(tool, installer)
        self.assertIn("safe_extract", installer)
        self.assertIn("-DENABLE_UTILS=ON", installer)
        self.assertIn('expected = f"{tool} version {POPLER_VERSION}"', installer)

    def assert_pinned_pandoc_installer_contract(self, installer: str) -> None:
        for required in (
            'PANDOC_VERSION = "3.10"',
            'PANDOC_SHA256 = "e0f8af62d0f267d22baa5bcefe6d5dda3a097ccc60de794b759fe03159923244"',
            "MAX_DOWNLOAD_BYTES = 40 * 1024 * 1024",
            "MAX_ARCHIVE_MEMBERS = 256",
            "MAX_EXTRACTED_BYTES = 160 * MEBIBYTE",
            'f"{ARCHIVE_ROOT}/bin/pandoc-lua": "pandoc"',
            'f"{ARCHIVE_ROOT}/bin/pandoc-server": "pandoc"',
            "member.issym()",
            "AUTHENTICATED_SKIPPED_SYMLINKS.get(member.name) == member.linkname",
            "if extracted_bytes > MAX_EXTRACTED_BYTES:",
            "if not member_path.parts or member_path.parts[0] != ARCHIVE_ROOT:",
            "if not member.isfile():",
            "if not executable.is_file():",
            'identity[0] != f"pandoc {PANDOC_VERSION}"',
            'platform.system() != "Linux"',
            'platform.machine() not in ("x86_64", "amd64")',
            'os.environ.get("GITHUB_PATH")',
            'os.environ.get("GITHUB_ENV")',
        ):
            self.assertIn(required, installer)

    def assert_ci_oxml_layout_package_inventory(self, ci: str) -> None:
        job = self.yaml_block(ci, "  package-oxml-layout:")
        inventory = self.yaml_step(job, "Check package inventory")
        script = self.yaml_run_script(inventory)
        listed_fonts = tuple(
            re.findall(
                r"^\s+(fonts/[^\s]+\.ttf)(?:\s*\\|\)\")$",
                script,
                re.MULTILINE,
            )
        )
        listed_legal = tuple(
            re.findall(
                r"^\s+(fonts/(?:LICENSE|NOTICE)-[^\s\\\)]+)(?:\s*\\|\)\")$",
                script,
                re.MULTILINE,
            )
        )
        fonts = workflow.REPO / "crates/oxml-layout/fonts"
        expected_fonts = tuple(
            f"fonts/{path.name}" for path in sorted(fonts.glob("*.ttf"))
        )
        expected_legal = tuple(
            f"fonts/{path.name}"
            for path in sorted((*fonts.glob("LICENSE-*"), *fonts.glob("NOTICE-*")))
        )
        self.assertEqual(len(expected_fonts), 32)
        self.assertEqual(len(expected_legal), 10)
        self.assertEqual(listed_fonts, expected_fonts)
        self.assertEqual(listed_legal, expected_legal)
        self.assertIn("diff -u", script)
        # F-X308: one compressed built-in asset ships beside each original TTF.
        self.assertEqual(
            tuple(f"{path}.zlib" for path in expected_fonts),
            tuple(
                f"fonts/{path.name}" for path in sorted(fonts.glob("*.ttf.zlib"))
            ),
        )
        self.assertIn("grep -E '^fonts/.*\\.ttf\\.zlib$' |", script)
        self.assertIn(
            """<(printf '%s\\n' "$expected_fonts" | sed 's/$/.zlib/') \\""",
            script,
        )
        self.assertIn("""<(printf '%s\\n' "$packaged_assets")""", script)

    def assert_pinned_libreoffice_installer_contract(self, installer: str) -> None:
        self.assertIn('LIBREOFFICE_VERSION = "26.2.5.2"', installer)
        self.assertIn(
            'LIBREOFFICE_SHA256 = "2f03bfb2ac9f33ea7c77331b4b7a23300fb0ed7443566046bf8b5bc51c1bed1e"',
            installer,
        )
        self.assertIn(
            '"https://downloadarchive.documentfoundation.org/libreoffice/old/26.2.5.2/"',
            installer,
        )
        self.assertIn("MAX_DOWNLOAD_BYTES = 224 * 1024 * 1024", installer)
        self.assertIn("MAX_ARCHIVE_MEMBERS = 256", installer)
        self.assertIn("MAX_EXTRACTED_BYTES = 256 * 1024 * 1024", installer)
        self.assertIn('INSTALL_ROOT = Path("/opt/libreoffice26.2")', installer)
        self.assertEqual(
            install_pinned_libreoffice.SYSTEM_RUNTIME_PACKAGES,
            (
                "libcairo2",
                "libcups2t64",
                "libdbus-1-3",
                "libfontconfig1",
                "libfreetype6",
                "libglib2.0-0t64",
                "libgssapi-krb5-2",
                "libnspr4",
                "libnss3",
                "libx11-6",
                "libx11-xcb1",
                "libxext6",
                "libxinerama1",
            ),
        )
        self.assertIn("safe_extract", installer)
        self.assertIn("apt-get", installer)
        self.assertIn("--no-install-recommends", installer)
        self.assertIn(
            '"LibreOffice 26.2.5.2 cd7284b4cbbfeb507e630c1aac019f4157393acb"',
            installer,
        )
        self.assertIn('os.environ.get("GITHUB_PATH")', installer)

    def assert_libreoffice_consumers_contract(self, ci: str) -> None:
        consumers = {
            "test": "Run full workspace suite",
            "msrv": "Run full workspace suite",
            "presentation-fidelity": "Run all-slide SSIM trend and completeness gate",
            "word-fidelity": "Run all-page Word SSIM trend and completeness gate",
        }
        for job_name, use_step in consumers.items():
            job = self.yaml_block(ci, f"  {job_name}:")
            self.assertIn("runs-on: ubuntu-24.04", job)
            install = self.yaml_step(job, "Install pinned LibreOffice 26.2.5.2")
            self.assertEqual(
                self.yaml_direct_lines(install, 8),
                ("run: python3 scripts/install_pinned_libreoffice.py",),
            )
            test_step = self.yaml_step(job, use_step)
            self.assertLess(job.index(install), job.index(test_step))
            self.assertNotIn("continue-on-error", install)
            self.assert_no_success_short_circuit(self.operative_lines(install))
        self.assertEqual(ci.count("python3 scripts/install_pinned_libreoffice.py"), 4)
        binding = self.yaml_block(ci, "  python-bindings:")
        mac_install = self.yaml_step(binding, "Install pinned LibreOffice 26.2.5.2")
        for required in (
            "https://downloadarchive.documentfoundation.org/libreoffice/old/26.2.5.2/mac/aarch64/LibreOffice_26.2.5.2_MacOS_aarch64.dmg",
            "--max-filesize 335544320",
            "c99fb4fe574437fc4cb820a4ca15271bca325920861f7139858b36d7f9df78ad",
            "hdiutil attach -readonly -nobrowse",
            "LibreOffice 26.2.5.2 cd7284b4cbbfeb507e630c1aac019f4157393acb",
        ):
            self.assertIn(required, mac_install)
        self.assertLess(mac_install.index("shasum -a 256 --check"), mac_install.index("hdiutil attach"))
        self.assertNotIn("continue-on-error", mac_install)

    def assert_poppler_consumers_contract(self, ci: str) -> None:
        consumers = {
            "test": "cargo test --workspace",
            "python-bindings": "Run full Python binding suite",
            "presentation-fidelity": "Run all-slide SSIM trend and completeness gate",
            "word-fidelity": "Run all-page Word SSIM trend and completeness gate",
            "msrv": "cargo test --workspace",
        }
        for job_name, use_marker in consumers.items():
            job = self.yaml_block(ci, f"  {job_name}:")
            step = self.yaml_step(job, "Install pinned Poppler 26.01.0")
            self.assertEqual(
                self.yaml_direct_lines(step, 8),
                ("shell: bash", "run: |"),
            )
            lines = self.yaml_run_lines(step)
            self.assertIn("python3 scripts/install_pinned_poppler.py", lines)
            self.assert_no_success_short_circuit(lines)
            self.assertLess(job.index(step), job.index(use_marker))
            self.assertFalse(
                any(
                    "continue-on-error:" in line
                    for line in self.operative_lines(job)
                )
            )
        self.assertEqual(ci.count("python3 scripts/install_pinned_poppler.py"), 5)
        self.assertNotIn("brew install poppler", ci)
        self.assertNotIn("apt-get install poppler-utils", ci)

    def assert_word_fidelity_ci_contract(self, ci: str) -> None:
        job = self.yaml_block(ci, "  word-fidelity:")
        self.assertIn("runs-on: ubuntu-24.04", self.yaml_direct_lines(job, 4))
        steps = self.yaml_steps(job)
        self.assertEqual(
            self.yaml_step_actions(steps[0]),
            ("actions/checkout@de0fac2e4500dabe0009e67214ff5f5447ce83dd",),
        )
        self.assertEqual(
            self.yaml_step_actions(steps[1]),
            ("dtolnay/rust-toolchain@4360b52568e2003a75bf9bc1d59f33a8e3fc893c",),
        )
        self.assertIn("toolchain: 1.97.1", self.operative_lines(steps[1]))
        self.assertEqual(
            self.yaml_step_actions(steps[2]),
            ("Swatinem/rust-cache@c19371144df3bb44fab255c43d04cbc2ab54d1c4",),
        )
        prime = self.yaml_step(job, "Prime locked Cargo dependencies")
        self.assertEqual(
            self.yaml_direct_lines(prime, 8),
            ("run: cargo fetch --locked",),
        )
        self.assertEqual(steps[3], prime)
        self.assertEqual(
            self.operative_lines(job).count("run: cargo fetch --locked"), 1
        )
        fetch = self.yaml_step(job, "Fetch pinned Word corpus")
        gate = self.yaml_step(
            job, "Run all-page Word SSIM trend and completeness gate"
        )
        upload = self.yaml_step(job, "Retain Word fidelity evidence")
        self.assertEqual(
            self.yaml_direct_lines(fetch, 8),
            ("run: python3 scripts/fetch_docx_corpus.py",),
        )
        self.assertEqual(
            self.operative_lines(gate),
            (
                "- name: Run all-page Word SSIM trend and completeness gate",
                "run: >-",
                "python3 scripts/docx_ssim_harness.py --check",
                '--output-dir "${RUNNER_TEMP}/word-fidelity"',
            ),
        )
        self.assertIn("if: always()", self.operative_lines(upload))
        self.assertIn(
            "${{ runner.temp }}/word-fidelity/gate-evidence.json", upload
        )
        self.assertIn("${{ runner.temp }}/word-fidelity/ssim-results.tsv", upload)
        self.assertIn("if-no-files-found: error", self.operative_lines(upload))
        self.assertNotIn("continue-on-error", job)
        self.assertLess(job.index(prime), job.index(fetch))
        self.assertLess(job.index(fetch), job.index(gate))
        self.assertLess(job.index(gate), job.index(upload))

    def test_word_fidelity_primes_locked_dependencies_before_offline_build(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_word_fidelity_ci_contract(ci)

    def test_word_fidelity_ci_gate_rejects_weakened_invocations(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_word_fidelity_ci_contract(ci)
        job = self.yaml_block(ci, "  word-fidelity:")
        gate = self.yaml_step(
            job, "Run all-page Word SSIM trend and completeness gate"
        )
        upload = self.yaml_step(job, "Retain Word fidelity evidence")
        prime = self.yaml_step(job, "Prime locked Cargo dependencies")
        test_job = self.yaml_block(ci, "  test:")
        test_checkout = self.yaml_steps(test_job)[0]
        wrong_job_test = test_job.replace(
            test_checkout, test_checkout + prime, 1
        )

        def mutate_word(old: str, new: str) -> str:
            return ci.replace(job, job.replace(old, new, 1), 1)

        mutations = {
            "missing-fetch": mutate_word(prime, ""),
            "unlocked-fetch": mutate_word(
                prime, prime.replace("cargo fetch --locked", "cargo fetch", 1)
            ),
            "duplicate-fetch": mutate_word(prime, prime + prime),
            "misplaced-fetch": mutate_word(
                job, job.replace(prime, "", 1).replace(gate, gate + prime, 1)
            ),
            "wrong-job-fetch": mutate_word(prime, "").replace(
                test_job, wrong_job_test, 1
            ),
            "missing-gate": mutate_word(gate, ""),
            "self-test-only": mutate_word(
                gate, gate.replace("--check", "--self-test", 1)
            ),
            "no-evidence-output": mutate_word(
                '          --output-dir "${RUNNER_TEMP}/word-fidelity"\n', ""
            ),
            "swallowed": mutate_word(
                gate,
                gate.replace(
                    "        run: >-\n",
                    "        continue-on-error: true\n        run: >-\n",
                    1,
                ),
            ),
            "missing-json": mutate_word(
                "            ${{ runner.temp }}/word-fidelity/gate-evidence.json\n",
                "",
            ),
            "warning-artifact": mutate_word(
                upload,
                upload.replace("if-no-files-found: error", "if-no-files-found: warn"),
            ),
        }
        for label, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label), self.assertRaises(AssertionError):
                self.assert_word_fidelity_ci_contract(mutated)

    def assert_workspace_oracle_environment_contract(self, ci: str) -> None:
        setup_action = (
            "astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d"
        )
        for job_name in ("test", "msrv"):
            job = self.yaml_block(ci, f"  {job_name}:")
            steps = self.yaml_steps(job)
            setup_steps = tuple(
                step
                for step in steps
                if self.yaml_step_actions(step) == (setup_action,)
            )
            self.assertEqual(len(setup_steps), 1, job_name)
            setup = setup_steps[0]
            self.assertEqual(
                self.yaml_direct_lines(setup, 8),
                (f"uses: {setup_action}", "with:"),
            )
            setup_with = self.yaml_block(setup, "        with:")
            self.assertEqual(
                self.yaml_direct_lines(setup_with, 10),
                ('version: "0.10.2"', "enable-cache: false"),
            )

            test_step = self.yaml_step(job, "Run full workspace suite")
            # F-X295 wraps the test job's workspace run in its literal
            # f295_cargo_members block. MSRV keeps the folded command.
            run_style = "run: |" if job_name == "test" else "run: >-"
            self.assertEqual(
                self.yaml_direct_lines(test_step, 8),
                ("env:", run_style),
            )
            environment = self.yaml_block(test_step, "        env:")
            expected_env = (
                'UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"',
                'RUST_MIN_STACK: "8388608"',
            )
            if job_name == "msrv":
                expected_env += ('RUSTUP_TOOLCHAIN: "1.93"',)
            self.assertEqual(self.yaml_direct_lines(environment, 10), expected_env)
            self.assertIn("cargo test --workspace", test_step)
            self.assert_no_success_short_circuit(self.operative_lines(test_step))
            self.assertLess(job.index(setup), job.index(test_step))
            self.assertNotIn("continue-on-error", setup + test_step)
        self.assertEqual(self.yaml_mapping_key_count(ci, "RUST_MIN_STACK"), 7)

    def assert_python_pr_job_contract(self, ci: str) -> None:
        triggers = self.yaml_block(ci, "on:")
        trigger_keys = tuple(
            line.split(":", 1)[0]
            for line in self.yaml_direct_lines(triggers, 2)
        )
        self.assertEqual(trigger_keys, ("push", "pull_request", "workflow_dispatch", "schedule"))
        pull_request = self.yaml_block(triggers, "  pull_request:")
        self.assertEqual(self.yaml_direct_lines(pull_request, 4), ())

        root_permissions = self.yaml_block(ci, "permissions:")
        self.assertEqual(
            self.yaml_direct_lines(root_permissions, 2),
            ("contents: read",),
        )
        operative_ci = self.operative_lines(ci)
        self.assert_semver_ci_signer_write_scope(ci)
        self.assertFalse(any("write-all" in line for line in operative_ci))
        self.assertFalse(any("PYTEST_ADDOPTS" in line for line in operative_ci))

        job = self.yaml_block(ci, "  python-bindings:")
        self.assertFalse(any("id-token:" in line or "attestations: write" in line for line in self.operative_lines(job)))
        direct = self.yaml_direct_lines(job, 4)
        self.assertEqual(
            direct,
            (
                "needs: changes",
                "if: needs.changes.outputs.python_bindings == 'true'",
                "name: Python bindings (${{ matrix.package.distribution }})",
                "runs-on: macos-26",
                "env:",
                "strategy:",
                "steps:",
            ),
        )
        self.assertFalse(
            any("continue-on-error:" in line for line in self.operative_lines(job))
        )
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(job, "    env:"), 6), (
            'CARGO_PROFILE_DEV_OPT_LEVEL: "2"', 'CARGO_PROFILE_DEV_DEBUG_ASSERTIONS: "true"',
            'CARGO_PROFILE_DEV_OVERFLOW_CHECKS: "true"',
        ))

        strategy = self.yaml_block(job, "    strategy:")
        self.assertEqual(
            self.yaml_direct_lines(strategy, 6),
            ("fail-fast: false", "matrix:"),
        )
        matrix = self.yaml_block(strategy, "      matrix:")
        self.assertEqual(self.yaml_direct_lines(matrix, 8), ("package:",))
        package = self.yaml_block(matrix, "        package:")
        self.assertEqual(
            self.yaml_direct_lines(package, 10),
            (
                "- { distribution: rdocx, crate: rdocx-py, "
                'oracle: "python-docx==1.2.0" }',
                "- { distribution: rpptx, crate: rpptx-py, "
                'oracle: "python-pptx==1.0.2" }',
            ),
        )

        steps = self.yaml_steps(job)
        identities = tuple(
            self.yaml_step_identity(step, position)
            for position, step in enumerate(steps)
        )
        required_order = (
            "step:0",
            "step:1",
            "step:2",
            "Set up Python 3.12",
            "Install pinned Poppler 26.01.0",
            "Install pinned LibreOffice 26.2.5.2",
            "Create isolated binding environment",
            "Run exact F295 embedded Word LOCAL members",
            "Build Python extension",
            "Prepare independent font acceptance inputs",
            "Run full Python binding suite",
            "Require exact F295 installed PPT LOCAL outcomes",
            "Validate retained compatibility report contracts",
        )
        self.assertEqual(identities, required_order)
        report = self.yaml_step(job, "Validate retained compatibility report contracts")
        self.assertEqual(self.yaml_direct_lines(report, 8), (
            "if: matrix.package.distribution == 'rdocx'",
            "run: python3 -m unittest -v scripts.test_sprint_workflow.CompatibilityReportTests",
        ))
        viewer = self.yaml_step(job, "Install pinned LibreOffice 26.2.5.2")
        self.assertEqual(
            self.yaml_direct_lines(viewer, 8),
            ("if: matrix.package.distribution == 'rpptx'", "shell: bash", "run: |"),
        )
        operative_viewer = "\n".join(self.operative_lines(viewer))
        for required in (
            "https://downloadarchive.documentfoundation.org/libreoffice/old/26.2.5.2/mac/aarch64/LibreOffice_26.2.5.2_MacOS_aarch64.dmg",
            "c99fb4fe574437fc4cb820a4ca15271bca325920861f7139858b36d7f9df78ad",
            "shasum -a 256 --check",
            "hdiutil attach -readonly -nobrowse",
            "LibreOffice 26.2.5.2 cd7284b4cbbfeb507e630c1aac019f4157393acb",
            "RPPTX_PINNED_SOFFICE=$soffice",
            '"$GITHUB_PATH"',
        ):
            self.assertIn(required, operative_viewer)
        self.assert_no_success_short_circuit(self.operative_lines(viewer))
        self.assertNotIn("continue-on-error", viewer)
        self.assertLess(job.index(viewer), job.index("Run full Python binding suite"))

        action_contract = (
            (
                steps[0],
                "actions/checkout@de0fac2e4500dabe0009e67214ff5f5447ce83dd",
            ),
            (
                steps[1],
                "dtolnay/rust-toolchain@4360b52568e2003a75bf9bc1d59f33a8e3fc893c",
            ),
            (
                steps[2],
                "Swatinem/rust-cache@c19371144df3bb44fab255c43d04cbc2ab54d1c4",
            ),
        )
        for action_step, expected_action in action_contract:
            self.assertEqual(self.yaml_step_actions(action_step), (expected_action,))
            self.assertEqual(self.yaml_direct_lines(action_step, 8), ())

        setup = self.yaml_step(job, "Set up Python 3.12")
        self.assertEqual(
            self.yaml_step_actions(setup),
            ("actions/setup-python@a309ff8b426b58ec0e2a45f0f869d46889d02405",),
        )
        self.assertEqual(
            self.yaml_direct_lines(setup, 8),
            (
                "uses: actions/setup-python@"
                "a309ff8b426b58ec0e2a45f0f869d46889d02405",
                "with:",
            ),
        )
        setup_with = self.yaml_block(setup, "        with:")
        self.assertEqual(
            self.yaml_direct_lines(setup_with, 10),
            ('python-version: "3.12.9"',),
        )

        poppler = self.yaml_step(job, "Install pinned Poppler 26.01.0")
        self.assertEqual(
            self.yaml_run_lines(poppler),
            (
                "brew install \\",
                "cmake ninja pkg-config fontconfig freetype jpeg-turbo \\",
                "libpng libtiff little-cms2 openjpeg cairo glib",
                "python3 scripts/install_pinned_poppler.py",
            ),
        )

        environment = self.yaml_step(job, "Create isolated binding environment")
        self.assertEqual(
            self.yaml_run_lines(environment),
            (
                'binding_venv="${RUNNER_TEMP}/${{ matrix.package.distribution }}-venv"',
                'python -m venv "$binding_venv"',
                'binding_python="$binding_venv/bin/python"',
                '"$binding_python" -m pip install \\',
                'maturin==1.13.3 \\',
                'pytest==9.1.1 \\',
                'Pillow==12.3.0 \\',
                'meson==1.9.1 \\',
                '"${{ matrix.package.oracle }}"',
            ),
        )

        build = self.yaml_step(job, "Build Python extension")
        build_lines = self.yaml_run_lines(build)
        self.assertEqual(
            build_lines,
            (
                'binding_venv="${RUNNER_TEMP}/${{ matrix.package.distribution }}-venv"',
                'binding_python="$binding_venv/bin/python"',
                'VIRTUAL_ENV="$binding_venv" \\',
                '"$binding_python" -m maturin develop --locked \\',
                '--manifest-path "crates/${{ matrix.package.crate }}/Cargo.toml"',
            ),
        )

        bootstrap = self.yaml_step(job, "Prepare independent font acceptance inputs")
        self.assertEqual(self.yaml_direct_lines(bootstrap, 8), ("shell: bash", "env:", "run: |"))
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(bootstrap, "        env:"), 10), ('CARGO_BUILD_JOBS: "4"',))
        self.assertEqual(self.yaml_run_lines(bootstrap), (
            'binding_venv="${RUNNER_TEMP}/${{ matrix.package.distribution }}-venv"',
            'binding_python="$binding_venv/bin/python"',
            'export PATH="$binding_venv/bin:$PATH"',
            '"$binding_python" -I -B crates/rdocx-py/tests/test_rendering_threads.py \\',
            '--prepare-fx195-inputs "${RUNNER_TEMP}/${{ matrix.package.distribution }}-font-inputs" \\',
            '--family "${{ matrix.package.distribution }}"',
        ))
        self.assertNotIn("continue-on-error", bootstrap)
        self.assert_no_success_short_circuit(self.yaml_run_lines(bootstrap))

        tests = self.yaml_step(job, "Run full Python binding suite")
        self.assertEqual(
            self.yaml_direct_lines(tests, 8),
            ("shell: bash", "run: |"),
        )
        test_lines = self.yaml_run_lines(tests)
        self.assertEqual(
            test_lines,
            (
                'binding_venv="${RUNNER_TEMP}/${{ matrix.package.distribution }}-venv"',
                'binding_python="$binding_venv/bin/python"',
                '"$binding_python" -m pytest "crates/${{ matrix.package.crate }}/tests" -m "not f295_final_growth and not s961_same_input" --junitxml "${RUNNER_TEMP}/${{ matrix.package.distribution }}-binding-tests.xml"',
            ),
        )
        self.assert_no_success_short_circuit(build_lines + test_lines)
        self.assertNotIn("|| true", job)
        self.assertNotIn("set +e", job)

        for rust_job_name in ("test", "clippy", "doc", "msrv"):
            rust_job = self.yaml_block(ci, f"  {rust_job_name}:")
            self.assertIn("--all-features", rust_job, rust_job_name)
            self.assertIn("--exclude rdocx-py", rust_job, rust_job_name)
            self.assertIn("--exclude rpptx-py", rust_job, rust_job_name)

    def test_python_pr_job_builds_both_extensions_before_pytest(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_python_pr_job_contract(ci)

    def assert_owner_compatibility_job(self, ci: str) -> None:
        job = self.yaml_block(ci, "  owner-compatibility:")
        self.assertEqual(self.yaml_direct_lines(job, 4), (
            "name: Owner unchanged compatibility corpus", "if: >-",
            'runs-on: ["${{ inputs.runner_label }}"]',
            "timeout-minutes: 120", "permissions:", "steps:",
        ))
        condition = job.split("    if: >-\n", 1)[1].split("    runs-on:", 1)[0]
        self.assertEqual(" ".join(condition.split()),
                         "github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true && "
                         "github.repository == 'tensorbee/rdocx' && github.actor == 'mantissaman' && "
                         "github.triggering_actor == 'mantissaman' && github.sha == inputs.source_sha && "
                         "github.ref == inputs.source_ref && startsWith(github.ref, 'refs/heads/') && "
                         "github.workflow_sha == inputs.workflow_sha")
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(job, "    permissions:"), 6), ("contents: read",))
        steps = self.yaml_steps(job)
        self.assertEqual(len(steps), 1)
        self.assertEqual(self.yaml_step_identity(steps[0], 0), "Execute and qualify the unchanged frozen corpus")
        for forbidden in ("uses:", "continue-on-error:", "upload-artifact", "id-token:", "always()"):
            self.assertNotIn(forbidden, job)
        self.assertIn("shell: /bin/bash --noprofile --norc -e -o pipefail {0}", steps[0])
        self.assertIn("working-directory: /private/tmp/S91.1-F-X227-owner-ci/source", steps[0])
        self.assertIn("compatibility-execute /private/tmp/S91.1-F-X227-owner-ci/execution-config.json", steps[0])
        self.assertIn("--qualification-wait-seconds 1800", steps[0])
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(steps[0], "        env:"), 10),
                         ("F_X227_CONFIG_SHA: ${{ inputs.config_sha }}",))
        script = self.yaml_run_script(steps[0])
        self.assertNotIn("${{", script)
        self.assertIn('[[ "$F_X227_CONFIG_SHA" =~ ^[0-9a-f]{64}$ ]]', script)
        self.assertIn('--config-sha "$F_X227_CONFIG_SHA"', script)

    def test_owner_compatibility_job_refuses_unreviewed_routing_and_actions(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_owner_compatibility_job(ci)
        owner = self.yaml_block(ci, "  owner-compatibility:")
        changes = {
            "actor": ("github.actor == 'mantissaman'", "true"),
            "triggering-actor": ("github.triggering_actor == 'mantissaman'", "true"),
            "manual": ("github.event_name == 'workflow_dispatch'", "true"),
            "reviewed-sha": ("github.sha == inputs.source_sha", "true"),
            "reviewed-ref": ("github.ref == inputs.source_ref", "true"),
            "reviewed-workflow": ("github.workflow_sha == inputs.workflow_sha", "true"),
            "default-labels": ('runs-on: ["${{ inputs.runner_label }}"]', 'runs-on: [self-hosted]'),
            "config-input": ("F_X227_CONFIG_SHA: ${{ inputs.config_sha }}", "F_X227_CONFIG_SHA: wrong"),
            "permission": ("contents: read", "contents: write"),
            "job-env": ("    steps:", "    env:\n      BASH_ENV: malicious\n    steps:"),
            "action": ("    steps:", "    steps:\n      - uses: malicious/action@main"),
            "timeout": ("timeout-minutes: 120", "timeout-minutes: 9999"),
            "shell": ("shell: /bin/bash --noprofile --norc -e -o pipefail {0}", "shell: sh"),
            "cwd": ("working-directory: /private/tmp/S91.1-F-X227-owner-ci/source", "working-directory: /tmp/other"),
        }
        for name, (old, new) in changes.items():
            self.assertIn(old, owner)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_owner_compatibility_job(ci.replace(owner, owner.replace(old, new, 1), 1))

    def test_owner_dispatch_aggregate_requires_only_its_actual_success(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        script = self.yaml_run_script(self.yaml_step(self.yaml_block(ci, "  ci-gate:"), "Validate filtered jobs"))
        env = self.ci_gate_environment(selected={}, results={}, changes_result="skipped", event_name="workflow_dispatch")
        env.update(OWNER_MODE="true", OWNER_RESULT="success")
        extras = ("NO_DEFAULT_FEATURES", "RELEASE_REGRESSIONS", "CLIPPY", "FMT", "DOC", "PACKAGE_OXML_LAYOUT")
        for key in extras:
            env[key + "_RESULT"] = "skipped"
        def run(values):
            return subprocess.run(("bash", "-eu", "-o", "pipefail", "-c", script), env=values, capture_output=True).returncode
        self.assertEqual(run(env), 0)
        for result in ("failure", "cancelled", "skipped", ""):
            self.assertNotEqual(run(dict(env, OWNER_RESULT=result)), 0)
        for key in (*extras, "TEST", "MSRV", "WASM", "PYTHON_BINDINGS", "PRESENTATION_FIDELITY", "WORD_FIDELITY", "HASH_HARNESS", "SUPPLY_CHAIN", "PROSE", "CHANGES", "F283"):
            self.assertNotEqual(run(dict(env, **{key + "_RESULT": "success"})), 0, key)
        self.assertNotEqual(run(dict(env, OWNER_MODE="false")), 0)
        exclusion = "!(github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true)"
        for name in ("changes", "no-default-features", "release-regressions", "clippy", "fmt", "doc", "package-oxml-layout"):
            self.assertIn(exclusion, self.yaml_block(ci, f"  {name}:"), name)

    def test_debug_optimized_binding_jobs_keep_all_debug_safety_guards(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_python_pr_job_contract(ci)
        binding = self.yaml_block(ci, "  python-bindings:")
        for old, new in [('CARGO_PROFILE_DEV_OPT_LEVEL: "2"', 'CARGO_PROFILE_DEV_OPT_LEVEL: "0"'),
                         ('CARGO_PROFILE_DEV_DEBUG_ASSERTIONS: "true"', 'CARGO_PROFILE_DEV_DEBUG_ASSERTIONS: "false"'),
                         ('CARGO_PROFILE_DEV_OVERFLOW_CHECKS: "true"', 'CARGO_PROFILE_DEV_OVERFLOW_CHECKS: "false"'),
                         ('maturin develop --locked', 'maturin develop --release --locked')]:
            self.assertIn(old, binding)
            with self.subTest(field=old), self.assertRaises(AssertionError):
                self.assert_python_pr_job_contract(ci.replace(binding, binding.replace(old, new, 1), 1))

    def test_python_font_bootstrap_cannot_be_skipped_or_narrowed(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        job = self.yaml_block(ci, "  python-bindings:")
        bootstrap = self.yaml_step(job, "Prepare independent font acceptance inputs")
        mutations = {
            "missing-bootstrap": ci.replace(bootstrap, "", 1),
            "wrong-family": ci.replace(bootstrap, bootstrap.replace(
                '--family "${{ matrix.package.distribution }}"', '--family "rdocx"'), 1),
            "failure-swallowed": ci.replace(bootstrap, bootstrap.replace(
                '        shell: bash', '        continue-on-error: true\n        shell: bash'), 1),
            "pillow-missing": ci.replace('            Pillow==12.3.0 \\\n', '', 1),
        }
        for name, changed in mutations.items():
            self.assertNotEqual(ci, changed, name)
            with self.subTest(mutation=name), self.assertRaises(AssertionError):
                self.assert_python_pr_job_contract(changed)

    def test_poppler_source_build_requires_source_compiler_and_tool_custody(self) -> None:
        digest = lambda path: hashlib.sha256(Path(path).read_bytes()).hexdigest()
        with tempfile.TemporaryDirectory() as temporary:
            directory = Path(temporary)
            source, compiler = directory / "source.tar.xz", directory / "compiler"
            source.write_bytes(b"bounded test source archive")
            compiler.write_bytes(b"test compiler bytes")
            tools = {}
            for name in install_pinned_poppler.TOOLS:
                path = directory / name
                path.write_bytes(("test executable " + name).encode())
                tools[name] = {"path": str(path), "sha256": digest(path)}
            receipt = {
                "status": "actual-source-build",
                "sourceURL": install_pinned_poppler.POPLER_URL,
                "sourceArchiveSHA256": digest(source), "sourceArchive": str(source),
                "installerSHA256": digest(install_pinned_poppler.__file__),
                "configureExit": 0, "compileExit": 0,
                "sourceAndCompilerGuardsPassed": True,
                "configureArgv": ["cmake", "-S", "source"],
                "compileArgv": ["cmake", "--build", "build"],
                "compiler": str(compiler), "compilerSHA256": digest(compiler),
                "compilerVersion": "test compiler identity", "tools": tools,
            }
            record = directory / "receipt.json"
            executable = Path(tools["pdftoppm"]["path"])
            def authenticate(value):
                record.write_text(json.dumps(value))
                install_pinned_poppler.authenticated_tool(record, digest(record), executable)
            with patch.object(install_pinned_poppler, "POPLER_SHA256", digest(source)):
                authenticate(receipt)
                for key, bad in [("status", "version-only"), ("sourceArchiveSHA256", "0" * 64),
                                 ("compilerSHA256", "0" * 64), ("compileExit", 1),
                                 ("sourceAndCompilerGuardsPassed", False)]:
                    with self.subTest(field=key), self.assertRaises(RuntimeError):
                        authenticate({**receipt, key: bad})
                authenticate(receipt)
                with self.assertRaisesRegex(RuntimeError, "receipt changed"):
                    install_pinned_poppler.authenticated_tool(record, "0" * 64, executable)
                executable.write_bytes(b"substituted same-version executable")
                with self.assertRaisesRegex(RuntimeError, "executable"):
                    authenticate(receipt)
                executable.write_bytes(b"test executable pdftoppm")
                source.write_bytes(b"substituted archive")
                with self.assertRaises(RuntimeError):
                    authenticate(receipt)

    def test_pinned_poppler_installer_contract(self) -> None:
        installer_path = workflow.REPO / "scripts/install_pinned_poppler.py"
        self.assertTrue(
            installer_path.is_file(),
            "F-X012 requires one shared pinned Poppler installer",
        )
        installer = installer_path.read_text(encoding="utf-8")
        self.assert_pinned_poppler_installer_contract(installer)

        mutations = {
            "wrong-version": installer.replace("26.01.0", "26.02.0"),
            "wrong-checksum": installer.replace(
                "1cb944a4b88847f5fb6551683bc799db59f04990f5d8be07aba2acbf38601089",
                "0" * 64,
            ),
            "missing-member-bound": installer.replace(
                "MAX_ARCHIVE_MEMBERS = 2_048",
                "MAX_ARCHIVE_MEMBERS = len(members)",
            ),
            "missing-runtime-identity": installer.replace(
                'expected = f"{tool} version {POPLER_VERSION}"',
                'expected = tool',
            ),
        }
        for label, mutated in mutations.items():
            with self.subTest(mutation=label), self.assertRaises(AssertionError):
                self.assert_pinned_poppler_installer_contract(mutated)

    def assert_pinned_pandoc_ci_gate(self, ci: str) -> None:
        job = self.yaml_block(ci, "  test:")
        install = self.yaml_step(job, "Install pinned Pandoc 3.10")
        gate = self.yaml_step(job, "Run pinned Pandoc texmath gate")
        workspace = self.yaml_step(job, "Run full workspace suite")
        self.assertEqual(
            self.operative_lines(install),
            (
                "- name: Install pinned Pandoc 3.10",
                "run: python3 scripts/install_pinned_pandoc.py",
            ),
        )
        self.assertEqual(
            self.operative_lines(gate),
            (
                "- name: Run pinned Pandoc texmath gate",
                "run: >-",
                "cargo test --locked -p rdocx",
                "math::tests::mathml_and_latex_conversion_matches_pinned_pandoc_texmath_trees",
                "--lib -- --ignored --exact --nocapture",
            ),
        )
        self.assertLess(job.index(install), job.index(gate))
        self.assertLess(job.index(gate), job.index(workspace))
        for step in (install, gate):
            self.assertNotIn("continue-on-error", step)
            self.assertNotIn("if: false", step)
            self.assert_no_success_short_circuit(self.operative_lines(step))

    def test_pinned_pandoc_installer_and_ci_gate_are_exact(self) -> None:
        installer_path = workflow.REPO / "scripts/install_pinned_pandoc.py"
        self.assertTrue(installer_path.is_file())
        installer = installer_path.read_text(encoding="utf-8")
        self.assert_pinned_pandoc_installer_contract(installer)

        mutations = {
            "missing-platform-rejection": installer.replace(
                'if platform.system() != "Linux" or platform.machine() not in ("x86_64", "amd64"):',
                "if False:",
                1,
            ),
            "missing-archive-root-rejection": installer.replace(
                "if not member_path.parts or member_path.parts[0] != ARCHIVE_ROOT:",
                "if False:",
                1,
            ),
            "missing-non-file-rejection": installer.replace(
                "if not member.isfile():",
                "if False:",
                1,
            ),
            "missing-extracted-size-cap": installer.replace(
                "if extracted_bytes > MAX_EXTRACTED_BYTES:",
                "if False:",
                1,
            ),
            "missing-expected-executable-check": installer.replace(
                "if not executable.is_file():",
                "if False:",
                1,
            ),
            "missing-runtime-identity": installer.replace(
                'identity[0] != f"pandoc {PANDOC_VERSION}"',
                "False",
                1,
            ),
        }
        for label, mutated in mutations.items():
            self.assertNotEqual(mutated, installer, label)
            with self.subTest(mutation=label), self.assertRaises(AssertionError):
                self.assert_pinned_pandoc_installer_contract(mutated)

        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_pinned_pandoc_ci_gate(ci)

    def test_ci_oxml_layout_package_inventory_matches_bundled_assets(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_ci_oxml_layout_package_inventory(ci)

        noto_entries = (
            "fonts/NotoSansArabic.ttf",
            "fonts/NotoSansDevanagari.ttf",
            "fonts/NotoSansHebrew-F266a-subset.ttf",
            "fonts/NotoSansJP-F266a-subset.ttf",
            "fonts/NotoSansKR-F266a-subset.ttf",
            "fonts/NotoSansSC-FX058-subset.ttf",
            "fonts/NotoSansThai.ttf",
            "fonts/LICENSE-Noto",
            "fonts/NOTICE-Noto",
        )
        for entry in noto_entries:
            mutated = ci.replace(entry, "", 1)
            self.assertNotEqual(mutated, ci, entry)
            with self.subTest(missing=entry), self.assertRaises(AssertionError):
                self.assert_ci_oxml_layout_package_inventory(mutated)
        mutated = ci.replace("""| sed 's/$/.zlib/')""", ")", 1)
        self.assertNotEqual(mutated, ci)
        with self.assertRaises(AssertionError):
            self.assert_ci_oxml_layout_package_inventory(mutated)

    def test_pinned_pandoc_installer_accepts_authenticated_archive_with_bounded_headroom(
        self,
    ) -> None:
        installer = (
            workflow.REPO / "scripts/install_pinned_pandoc.py"
        ).read_text(encoding="utf-8")
        self.assert_pinned_pandoc_installer_contract(installer)

        authenticated_payload_bytes = 162_406_703
        ceiling = install_pinned_pandoc.MAX_EXTRACTED_BYTES
        self.assertEqual(ceiling, 160 * install_pinned_pandoc.MEBIBYTE)
        self.assertGreater(ceiling, authenticated_payload_bytes)
        self.assertLess(ceiling - authenticated_payload_bytes, ceiling // 25)

        for replacement in ("154 * MEBIBYTE", "256 * MEBIBYTE"):
            mutated = installer.replace("160 * MEBIBYTE", replacement, 1)
            self.assertNotEqual(mutated, installer, replacement)
            with self.subTest(bound=replacement), self.assertRaises(AssertionError):
                self.assert_pinned_pandoc_installer_contract(mutated)

        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)

            def write_archive(
                path: Path,
                members: tuple[tuple[str, bytes, str], ...],
            ) -> None:
                with tarfile.open(path, mode="w:gz") as archive:
                    executable = tarfile.TarInfo("pandoc-3.10/bin/pandoc")
                    executable.mode = 0o755
                    executable.size = len(b"reviewed pandoc")
                    archive.addfile(executable, io.BytesIO(b"reviewed pandoc"))
                    for name, member_type, linkname in members:
                        member = tarfile.TarInfo(name)
                        member.type = member_type
                        member.linkname = linkname
                        archive.addfile(member)

            exact_aliases = (
                ("pandoc-3.10/bin/pandoc-server", tarfile.SYMTYPE, "pandoc"),
                ("pandoc-3.10/bin/pandoc-lua", tarfile.SYMTYPE, "pandoc"),
            )
            accepted_archive = root / "accepted.tar.gz"
            write_archive(accepted_archive, exact_aliases)
            accepted_root = root / "accepted"
            executable = install_pinned_pandoc.safe_extract(
                accepted_archive,
                accepted_root,
            )
            self.assertEqual(executable.read_bytes(), b"reviewed pandoc")
            for name, _, _ in exact_aliases:
                alias = accepted_root / name
                self.assertFalse(alias.exists(), name)
                self.assertFalse(alias.is_symlink(), name)

            rejected_members = (
                (
                    "wrong-name",
                    "pandoc-3.10/bin/pandoc-other",
                    tarfile.SYMTYPE,
                    "pandoc",
                ),
                (
                    "wrong-target",
                    "pandoc-3.10/bin/pandoc-server",
                    tarfile.SYMTYPE,
                    "other",
                ),
                (
                    "hardlink",
                    "pandoc-3.10/bin/pandoc-server",
                    tarfile.LNKTYPE,
                    "pandoc",
                ),
                ("character-device", "pandoc-3.10/dev", tarfile.CHRTYPE, ""),
                ("block-device", "pandoc-3.10/block", tarfile.BLKTYPE, ""),
                ("fifo", "pandoc-3.10/fifo", tarfile.FIFOTYPE, ""),
            )
            for label, name, member_type, linkname in rejected_members:
                archive = root / f"{label}.tar.gz"
                write_archive(archive, ((name, member_type, linkname),))
                with self.subTest(member=label), self.assertRaisesRegex(
                    RuntimeError,
                    "non-file entry",
                ):
                    install_pinned_pandoc.safe_extract(
                        archive,
                        root / f"extract-{label}",
                    )

    def test_pinned_pandoc_ci_gate_rejects_disabled_or_noop_steps(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        job = self.yaml_block(ci, "  test:")
        install = self.yaml_step(job, "Install pinned Pandoc 3.10")
        gate = self.yaml_step(job, "Run pinned Pandoc texmath gate")
        workspace = self.yaml_step(job, "Run full workspace suite")
        mutations = {
            "missing-gate": ci.replace(gate, "", 1),
            "install-if-false": ci.replace(
                install,
                install.replace("        run:", "        if: false\n        run:", 1),
                1,
            ),
            "install-continue-on-error": ci.replace(
                install,
                install.replace(
                    "        run:",
                    "        continue-on-error: true\n        run:",
                    1,
                ),
                1,
            ),
            "install-noop": ci.replace(
                install,
                install.replace(
                    "run: python3 scripts/install_pinned_pandoc.py",
                    "run: python3 -c 'pass'",
                ),
                1,
            ),
            "gate-if-false": ci.replace(
                gate,
                gate.replace("        run:", "        if: false\n        run:", 1),
                1,
            ),
            "gate-continue-on-error": ci.replace(
                gate,
                gate.replace(
                    "        run:",
                    "        continue-on-error: true\n        run:",
                    1,
                ),
                1,
            ),
            "gate-noop": ci.replace(
                gate,
                gate.replace(
                    "cargo test --locked -p rdocx",
                    "python3 -c 'pass'",
                ),
                1,
            ),
            "gate-after-workspace": ci.replace(gate, "", 1).replace(
                workspace,
                workspace + gate,
                1,
            ),
        }
        for label, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label), self.assertRaises(AssertionError):
                self.assert_pinned_pandoc_ci_gate(mutated)

    def test_pinned_pandoc_installer_enforces_archive_guards(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            with patch.object(
                install_pinned_pandoc.urllib.request,
                "urlopen",
                return_value=io.BytesIO(b"not the reviewed Pandoc source"),
            ):
                with self.assertRaisesRegex(RuntimeError, "SHA-256"):
                    install_pinned_pandoc.download_archive(root / "wrong.tar.gz")

            archive_path = root / "unsafe.tar.gz"
            with tarfile.open(archive_path, mode="w:gz") as archive:
                member = tarfile.TarInfo("pandoc-3.10/../../escape")
                member.size = 0
                archive.addfile(member, io.BytesIO())
            with self.assertRaisesRegex(RuntimeError, "unsafe path"):
                install_pinned_pandoc.safe_extract(
                    archive_path,
                    root / "extract",
                )

            occupied = root / "occupied"
            executable = occupied / "bin" / "pandoc"
            executable.parent.mkdir(parents=True)
            executable.write_text("not the reviewed executable", encoding="utf-8")
            with (
                patch.object(
                    install_pinned_pandoc.platform,
                    "system",
                    return_value="Linux",
                ),
                patch.object(
                    install_pinned_pandoc.platform,
                    "machine",
                    return_value="x86_64",
                ),
                patch.object(install_pinned_pandoc, "download_archive") as download,
                self.assertRaisesRegex(RuntimeError, "prefix must be absent or empty"),
            ):
                install_pinned_pandoc.install(occupied)
            download.assert_not_called()

    def test_workspace_viewer_jobs_install_pinned_libreoffice(self) -> None:
        installer_path = workflow.REPO / "scripts/install_pinned_libreoffice.py"
        self.assertTrue(
            installer_path.is_file(),
            "F-X012 requires one pinned Linux LibreOffice installer",
        )
        installer = installer_path.read_text(encoding="utf-8")
        self.assert_pinned_libreoffice_installer_contract(installer)

        mutations = {
            "wrong-version": installer.replace("26.2.5.2", "26.2.6.0"),
            "wrong-checksum": installer.replace(
                "2f03bfb2ac9f33ea7c77331b4b7a23300fb0ed7443566046bf8b5bc51c1bed1e",
                "0" * 64,
            ),
            "missing-member-bound": installer.replace(
                "MAX_ARCHIVE_MEMBERS = 256",
                "MAX_ARCHIVE_MEMBERS = len(members)",
            ),
            "recommended-packages": installer.replace(
                '"--no-install-recommends",', '"--install-recommends",'
            ),
        }
        for label, mutated in mutations.items():
            with self.subTest(installer_mutation=label), self.assertRaises(
                AssertionError
            ):
                self.assert_pinned_libreoffice_installer_contract(mutated)

        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_libreoffice_consumers_contract(ci)
        for job_name in ("test", "msrv", "presentation-fidelity", "word-fidelity"):
            job = self.yaml_block(ci, f"  {job_name}:")
            install = self.yaml_step(job, "Install pinned LibreOffice 26.2.5.2")
            for label, mutated_install in {
                "missing": "",
                "if-false": install.replace(
                    "        run:", "        if: false\n        run:", 1
                ),
                "continue-on-error": install.replace(
                    "        run:",
                    "        continue-on-error: true\n        run:",
                    1,
                ),
                "exit-zero": install.replace(
                    "        run: python3",
                    "        run: exit 0\n          python3",
                    1,
                ),
            }.items():
                mutated = ci.replace(install, mutated_install, 1)
                with self.subTest(job=job_name, mutation=label), self.assertRaises(
                    AssertionError
                ):
                    self.assert_libreoffice_consumers_contract(mutated)

        for label, mutated in {
            "unbounded-macos-download": ci.replace("--max-filesize 335544320", ""),
            "wrong-macos-checksum": ci.replace(
                "c99fb4fe574437fc4cb820a4ca15271bca325920861f7139858b36d7f9df78ad",
                "0" * 64,
            ),
            "writable-macos-mount": ci.replace("hdiutil attach -readonly", "hdiutil attach"),
        }.items():
            with self.subTest(macos_mutation=label), self.assertRaises(AssertionError):
                self.assert_libreoffice_consumers_contract(mutated)

    def test_pinned_libreoffice_installer_enforces_runtime_guards(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            with patch.object(
                install_pinned_libreoffice.urllib.request,
                "urlopen",
                return_value=io.BytesIO(b"not the reviewed LibreOffice source"),
            ):
                with self.assertRaisesRegex(RuntimeError, "SHA-256"):
                    install_pinned_libreoffice.download_archive(root / "wrong.tar.gz")

            with (
                patch.object(install_pinned_libreoffice, "MAX_DOWNLOAD_BYTES", 8),
                patch.object(
                    install_pinned_libreoffice.urllib.request,
                    "urlopen",
                    return_value=io.BytesIO(b"x" * 9),
                ),
            ):
                with self.assertRaisesRegex(RuntimeError, "download bound"):
                    install_pinned_libreoffice.download_archive(root / "large.tar.gz")

            archive_path = root / "too-many.tar.gz"
            with tarfile.open(archive_path, mode="w:gz") as archive:
                for index in range(
                    install_pinned_libreoffice.MAX_ARCHIVE_MEMBERS + 1
                ):
                    member = tarfile.TarInfo(
                        f"{install_pinned_libreoffice.ARCHIVE_ROOT}/member-{index}"
                    )
                    member.size = 0
                    archive.addfile(member, io.BytesIO())
            with patch.object(
                tarfile.TarFile,
                "getmembers",
                side_effect=AssertionError("unbounded member-table allocation"),
            ):
                with self.assertRaisesRegex(RuntimeError, "member-count"):
                    install_pinned_libreoffice.safe_extract(
                        archive_path,
                        root / "extract",
                    )

            unsafe_archive = root / "unsafe.tar.gz"
            with tarfile.open(unsafe_archive, mode="w:gz") as archive:
                member = tarfile.TarInfo(
                    f"{install_pinned_libreoffice.ARCHIVE_ROOT}/../../escape"
                )
                member.size = 0
                archive.addfile(member, io.BytesIO())
            with self.assertRaisesRegex(RuntimeError, "unsafe path"):
                install_pinned_libreoffice.safe_extract(
                    unsafe_archive,
                    root / "unsafe-extract",
                )

            unsupported_archive = root / "unsupported.tar.gz"
            with tarfile.open(unsupported_archive, mode="w:gz") as archive:
                member = tarfile.TarInfo(
                    f"{install_pinned_libreoffice.ARCHIVE_ROOT}/unsupported"
                )
                member.type = tarfile.SYMTYPE
                member.linkname = "target"
                archive.addfile(member)
            with self.assertRaisesRegex(RuntimeError, "non-file entry"):
                install_pinned_libreoffice.safe_extract(
                    unsupported_archive,
                    root / "unsupported-extract",
                )

            core_package = (
                f"libobasis26.2-core_{install_pinned_libreoffice.LIBREOFFICE_VERSION}"
                "-2_amd64.deb"
            )
            impress_package = (
                f"libreoffice26.2-impress_{install_pinned_libreoffice.LIBREOFFICE_VERSION}"
                "-2_amd64.deb"
            )
            for missing, present in (
                ("libobasis26.2-core", impress_package),
                ("libreoffice26.2-impress", core_package),
            ):
                incomplete_archive = root / f"missing-{missing}.tar.gz"
                with tarfile.open(incomplete_archive, mode="w:gz") as archive:
                    member = tarfile.TarInfo(
                        f"{install_pinned_libreoffice.ARCHIVE_ROOT}/DEBS/{present}"
                    )
                    member.size = 0
                    archive.addfile(member, io.BytesIO())
                with self.subTest(missing=missing), self.assertRaisesRegex(
                    RuntimeError, f"missing {missing}"
                ):
                    install_pinned_libreoffice.safe_extract(
                        incomplete_archive,
                        root / f"missing-{missing}-extract",
                    )

            oversized_member = tarfile.TarInfo(
                f"{install_pinned_libreoffice.ARCHIVE_ROOT}/oversized"
            )
            oversized_member.size = (
                install_pinned_libreoffice.MAX_EXTRACTED_BYTES + 1
            )
            with patch.object(
                install_pinned_libreoffice.tarfile,
                "open",
                return_value=contextlib.nullcontext((oversized_member,)),
            ):
                with self.assertRaisesRegex(RuntimeError, "extracted-size"):
                    install_pinned_libreoffice.safe_extract(
                        root / "unused.tar.gz",
                        root / "oversized-extract",
                    )

            fake_soffice = root / "soffice"
            fake_soffice.write_text("not used", encoding="utf-8")
            wrong_identity = subprocess.CompletedProcess(
                [str(fake_soffice), "--version"],
                0,
                stdout="LibreOffice 99.0.0\n",
                stderr="",
            )
            with patch.object(
                install_pinned_libreoffice.subprocess,
                "run",
                return_value=wrong_identity,
            ):
                with self.assertRaisesRegex(RuntimeError, "unexpected LibreOffice"):
                    install_pinned_libreoffice.verify_soffice(fake_soffice)

            populated = root / "populated-prefix"
            populated.mkdir()
            with (
                patch.object(install_pinned_libreoffice, "INSTALL_ROOT", populated),
                patch.object(install_pinned_libreoffice.platform, "system", return_value="Linux"),
                patch.object(install_pinned_libreoffice.platform, "machine", return_value="x86_64"),
                patch.object(
                    install_pinned_libreoffice,
                    "download_archive",
                    side_effect=AssertionError("populated prefix must fail first"),
                ),
            ):
                with self.assertRaisesRegex(RuntimeError, "prefix must be absent"):
                    install_pinned_libreoffice.install()

            deb_root = root / "complete" / "DEBS"
            deb_root.mkdir(parents=True)
            for package in (core_package, impress_package):
                (deb_root / package).write_bytes(b"package")
            events: list[str] = []

            def record_download(_destination: Path) -> None:
                events.append("download")

            def record_install(command: list[str], *, check: bool) -> None:
                self.assertTrue(check)
                self.assertEqual(command[:5], ["sudo", "apt-get", "install", "--yes", "--no-install-recommends"])
                for package in install_pinned_libreoffice.SYSTEM_RUNTIME_PACKAGES:
                    self.assertIn(package, command)
                self.assertIn(str(deb_root / core_package), command)
                self.assertIn(str(deb_root / impress_package), command)
                events.append("install")

            with (
                patch.object(install_pinned_libreoffice, "INSTALL_ROOT", root / "absent"),
                patch.object(install_pinned_libreoffice.platform, "system", return_value="Linux"),
                patch.object(install_pinned_libreoffice.platform, "machine", return_value="x86_64"),
                patch.dict(os.environ, {"RUNNER_TEMP": str(root)}),
                patch.object(install_pinned_libreoffice, "download_archive", side_effect=record_download),
                patch.object(
                    install_pinned_libreoffice,
                    "safe_extract",
                    side_effect=lambda _archive, _destination: (
                        events.append("extract") or deb_root
                    ),
                ),
                patch.object(install_pinned_libreoffice.subprocess, "run", side_effect=record_install),
                patch.object(
                    install_pinned_libreoffice,
                    "verify_soffice",
                    side_effect=lambda: events.append("verify"),
                ),
                patch.object(
                    install_pinned_libreoffice,
                    "expose_soffice",
                    side_effect=lambda: events.append("expose"),
                ),
            ):
                install_pinned_libreoffice.install()
            self.assertEqual(
                events,
                ["download", "extract", "install", "verify", "expose"],
            )

    def test_pinned_poppler_installer_enforces_its_runtime_guards(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)

            with patch.object(
                install_pinned_poppler.urllib.request,
                "urlopen",
                return_value=io.BytesIO(b"not the reviewed Poppler source"),
            ):
                with self.assertRaisesRegex(RuntimeError, "SHA-256"):
                    install_pinned_poppler.download_archive(root / "poppler.tar.xz")

            with patch.object(
                install_pinned_poppler.urllib.request,
                "urlopen",
                return_value=io.BytesIO(
                    b"x" * (install_pinned_poppler.MAX_DOWNLOAD_BYTES + 1)
                ),
            ):
                with self.assertRaisesRegex(RuntimeError, "download bound"):
                    install_pinned_poppler.download_archive(root / "too-large.tar.xz")

            archive_path = root / "too-many-members.tar.xz"
            with tarfile.open(archive_path, mode="w:xz") as archive:
                for index in range(install_pinned_poppler.MAX_ARCHIVE_MEMBERS + 1):
                    member = tarfile.TarInfo(f"poppler-26.01.0/member-{index}")
                    member.size = 0
                    archive.addfile(member, io.BytesIO())
            with patch.object(
                tarfile.TarFile,
                "getmembers",
                side_effect=AssertionError("unbounded member-table allocation"),
            ):
                with self.assertRaisesRegex(RuntimeError, "member-count"):
                    install_pinned_poppler.safe_extract(
                        archive_path,
                        root / "extract",
                    )

            oversized_member = tarfile.TarInfo("poppler-26.01.0/oversized")
            oversized_member.size = install_pinned_poppler.MAX_EXTRACTED_BYTES + 1
            with patch.object(
                install_pinned_poppler.tarfile,
                "open",
                return_value=contextlib.nullcontext((oversized_member,)),
            ):
                with self.assertRaisesRegex(RuntimeError, "extracted-size"):
                    install_pinned_poppler.safe_extract(
                        root / "unused.tar.xz",
                        root / "oversized-extract",
                    )

            for wrong_tool in install_pinned_poppler.TOOLS:
                prefix = root / f"wrong-{wrong_tool}"
                binary_root = prefix / "bin"
                binary_root.mkdir(parents=True)
                for tool in install_pinned_poppler.TOOLS:
                    version = "99.0.0" if tool == wrong_tool else "26.01.0"
                    executable = binary_root / tool
                    executable.write_text(
                        f"#!/bin/sh\necho '{tool} version {version}' >&2\n",
                        encoding="utf-8",
                    )
                    executable.chmod(0o755)
                with self.subTest(wrong_tool=wrong_tool), self.assertRaisesRegex(
                    RuntimeError,
                    f"unexpected {wrong_tool} identity",
                ):
                    install_pinned_poppler.verify_tools(prefix)

    def test_pinned_poppler_installer_rejects_a_populated_prefix(self) -> None:
        with tempfile.TemporaryDirectory() as temp:
            prefix = Path(temp) / "populated"
            binary_root = prefix / "bin"
            binary_root.mkdir(parents=True)
            for tool in install_pinned_poppler.TOOLS:
                executable = binary_root / tool
                executable.write_text(
                    f"#!/bin/sh\necho '{tool} version 26.01.0' >&2\n",
                    encoding="utf-8",
                )
                executable.chmod(0o755)
            with patch.object(
                install_pinned_poppler,
                "download_archive",
                side_effect=AssertionError("download must not be bypassed"),
            ):
                with self.assertRaisesRegex(RuntimeError, "prefix must be empty"):
                    install_pinned_poppler.build(prefix)

    def test_every_poppler_consumer_uses_the_pinned_installer(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_poppler_consumers_contract(ci)
        for job_name in (
            "test",
            "python-bindings",
            "presentation-fidelity",
            "word-fidelity",
            "msrv",
        ):
            marker = f"  {job_name}:"
            job = self.yaml_block(ci, marker)
            step = self.yaml_step(job, "Install pinned Poppler 26.01.0")
            mutated_job = job.replace(
                "          python3 scripts/install_pinned_poppler.py\n", "", 1
            )
            mutated = ci.replace(job, mutated_job, 1)
            with self.subTest(missing_consumer=job_name), self.assertRaises(
                AssertionError
            ):
                self.assert_poppler_consumers_contract(mutated)
            for policy in ("if: false", "continue-on-error: true"):
                weakened_step = step.replace(
                    "        shell: bash\n",
                    f"        {policy}\n        shell: bash\n",
                    1,
                )
                weakened = ci.replace(step, weakened_step, 1)
                with self.subTest(job=job_name, policy=policy), self.assertRaises(
                    AssertionError
                ):
                    self.assert_poppler_consumers_contract(weakened)
            short_circuited_step = step.replace(
                "        run: |\n",
                "        run: |\n          exit 0\n",
                1,
            )
            short_circuited = ci.replace(step, short_circuited_step, 1)
            with self.subTest(job=job_name, policy="exit 0"), self.assertRaises(
                AssertionError
            ):
                self.assert_poppler_consumers_contract(short_circuited)

    def test_workspace_oracle_jobs_pin_uv_cache_and_stack(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_workspace_oracle_environment_contract(ci)
        mutations = {
            "msrv-uses-repository-toolchain": ci.replace(
                '          RUSTUP_TOOLCHAIN: "1.93"\n', "", 1
            ),
            "global-stack": ci.replace(
                "  CARGO_TERM_COLOR: always\n",
                "  CARGO_TERM_COLOR: always\n  RUST_MIN_STACK: \"8388608\"\n",
                1,
            ),
            "global-quoted-stack": ci.replace(
                "  CARGO_TERM_COLOR: always\n",
                "  CARGO_TERM_COLOR: always\n  \"RUST_MIN_STACK\": \"8388608\"\n",
                1,
            ),
            "global-spaced-stack": ci.replace(
                "  CARGO_TERM_COLOR: always\n",
                "  CARGO_TERM_COLOR: always\n  RUST_MIN_STACK : \"8388608\"\n",
                1,
            ),
            "global-quoted-spaced-stack": ci.replace(
                "  CARGO_TERM_COLOR: always\n",
                "  CARGO_TERM_COLOR: always\n  \"RUST_MIN_STACK\" : \"8388608\"\n",
                1,
            ),
        }
        for job_name in ("test", "msrv"):
            job = self.yaml_block(ci, f"  {job_name}:")
            test_step = self.yaml_step(job, "Run full workspace suite")
            run_header = "        run: |\n" if job_name == "test" else "        run: >-\n"
            self.assertIn(run_header, test_step, job_name)
            mutations.update(
                {
                    f"{job_name}-wrong-action": ci.replace(
                        job,
                        job.replace(
                            "astral-sh/setup-uv@"
                            "20cfd1bf945f4377ade1205e4dbc17946fc9a30d",
                            "astral-sh/setup-uv@main",
                            1,
                        ),
                        1,
                    ),
                    f"{job_name}-wrong-uv-version": ci.replace(
                        job,
                        job.replace(
                            'version: "0.10.2"', 'version: "latest"', 1
                        ),
                        1,
                    ),
                    f"{job_name}-shared-home-cache": ci.replace(
                        job,
                        job.replace(
                            'UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"',
                            'UV_CACHE_DIR: "~/.cache/uv"',
                            1,
                        ),
                        1,
                    ),
                    f"{job_name}-default-stack": ci.replace(
                        test_step,
                        test_step.replace(
                            '          RUST_MIN_STACK: "8388608"\n', "", 1
                        ),
                        1,
                    ),
                    f"{job_name}-exit-zero": ci.replace(
                        test_step,
                        test_step.replace(
                            run_header,
                            run_header + "          exit 0\n",
                            1,
                        ),
                        1,
                    ),
                }
            )
        for label, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label), self.assertRaises(AssertionError):
                self.assert_workspace_oracle_environment_contract(mutated)

    def test_wasm_job_accepts_the_official_binaryen_125_identity(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        job = self.yaml_block(ci, "  wasm:")
        install = self.yaml_step(job, "Install wasm-opt 125")
        self.assertIn(
            'wasm-opt version 125 (version_125)',
            "\n".join(self.yaml_run_lines(install)),
        )

    def test_workspace_test_jobs_fetch_the_pinned_presentation_corpus(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        for job_name in ("test", "msrv"):
            with self.subTest(job=job_name):
                job = self.yaml_block(ci, f"  {job_name}:")
                fetch = self.yaml_step(job, "Fetch pinned presentation corpus")
                self.assertEqual(
                    self.yaml_direct_lines(fetch, 8),
                    ("run: python3 scripts/fetch_pptx_corpus.py",),
                )
                test_steps = tuple(
                    step
                    for step in self.yaml_steps(job)
                    if "cargo test --workspace" in step
                )
                self.assertEqual(len(test_steps), 1)
                self.assertLess(job.index(fetch), job.index(test_steps[0]))
                self.assertNotIn("continue-on-error", fetch)

    def test_presentation_corpus_fetcher_recovers_transient_open_and_partial_reads(self) -> None:
        import http.client
        import urllib.error

        payload = b"complete pinned presentation"
        entry = ("test.pptx", "test-producer", hashlib.sha256(payload).hexdigest(),
                 "https://example.com/test.pptx")

        class InterruptedResponse(io.BytesIO):
            def __init__(self, error: Exception) -> None:
                super().__init__(b"discarded first-attempt prefix")
                self.error = error
                self.reads = 0

            def read(self, size: int = -1) -> bytes:
                self.reads += 1
                if self.reads == 1:
                    return super().read(5)
                raise self.error

        for kind in ("open", "incomplete-read", "reset-read"):
            with self.subTest(kind=kind), tempfile.TemporaryDirectory() as directory:
                output = Path(directory)
                destination = output / entry[0]
                destination.write_bytes(b"old destination")
                first = (urllib.error.URLError(TimeoutError("temporary open timeout"))
                         if kind == "open" else InterruptedResponse(
                             http.client.IncompleteRead(b"unreturned partial", 20)
                             if kind == "incomplete-read" else ConnectionResetError("temporary read reset")))
                complete = io.BytesIO(payload)

                def before_retry(_seconds: int) -> None:
                    self.assertFalse((output / ".test.pptx.download").exists())
                    if isinstance(first, InterruptedResponse):
                        self.assertTrue(first.closed)

                with (patch.object(fetch_pptx_corpus.urllib.request, "urlopen",
                                   side_effect=[first, complete]) as opened,
                      patch("time.sleep", side_effect=before_retry) as sleep,
                      contextlib.redirect_stdout(io.StringIO()),
                      contextlib.redirect_stderr(io.StringIO()) as failures):
                    fetch_pptx_corpus.fetch(output, [entry])
                self.assertEqual(destination.read_bytes(), payload)
                self.assertEqual(opened.call_count, 2)
                self.assertEqual([call.args for call in sleep.call_args_list], [(1,)])
                for call in opened.call_args_list:
                    self.assertEqual(call.args[0].full_url, entry[3])
                    self.assertEqual(call.args[0].get_header("User-agent"), "rdocx-corpus-fetcher/1")
                    self.assertEqual(call.kwargs, {"timeout": 60})
                self.assertIn("test.pptx", failures.getvalue())
                self.assertIn("1/3", failures.getvalue())
                self.assertTrue(complete.closed)
                if isinstance(first, InterruptedResponse):
                    self.assertTrue(first.closed)
                self.assertEqual(list(output.iterdir()), [destination])

    def test_presentation_corpus_fetcher_classifies_only_transient_transport(self) -> None:
        import errno
        import http.client
        import socket
        import ssl
        import urllib.error

        payload = b"complete"
        entry = ("test.pptx", "producer", hashlib.sha256(payload).hexdigest(), "https://example.com/test.pptx")
        cycle = urllib.error.URLError("cyclic reason")
        cycle.reason = cycle
        class ErrorBody(io.BytesIO):
            def read(self, _size: int = -1) -> bytes:
                raise AssertionError("HTTP error payload must not be read")

        cases = [(f"http-{code}", urllib.error.HTTPError(entry[3], code, "status", {}, ErrorBody(b"not read")),
                  code in {429, 500, 502, 503, 504}) for code in (429, 500, 502, 503, 504, 403, 404, 501)]
        cases.extend([
            ("timeout", TimeoutError("timeout"), True),
            ("reset", ConnectionResetError("reset"), True),
            ("aborted", ConnectionAbortedError("aborted"), True),
            ("refused", ConnectionRefusedError("refused"), True),
            ("temporary-dns", socket.gaierror(socket.EAI_AGAIN, "again"), True),
            ("permanent-dns", socket.gaierror(socket.EAI_NONAME, "unknown"), False),
            ("remote-disconnected", http.client.RemoteDisconnected("closed"), True),
            ("incomplete-read", http.client.IncompleteRead(b"prefix", 10), True),
            ("wrapped-http", urllib.error.URLError(urllib.error.HTTPError(entry[3], 503, "status", {}, ErrorBody(b"not read"))), True),
            ("wrapped-timeout", urllib.error.URLError(TimeoutError("wrapped")), True),
            ("nested-timeout", urllib.error.URLError(urllib.error.URLError(TimeoutError("nested"))), True),
            ("certificate", ssl.SSLCertVerificationError("certificate"), False),
            ("wrapped-certificate", urllib.error.URLError(ssl.CertificateError("certificate")), False),
            ("generic-ssl", ssl.SSLError("not a temporary transport classification"), False),
            ("wrapped-ssl", urllib.error.URLError(ssl.SSLError("SSL")), False),
            ("string-reason", urllib.error.URLError("timed out"), False),
            ("cyclic-reason", cycle, False),
            ("generic-oserror", OSError("unknown"), False),
        ])
        for name in ("ETIMEDOUT", "ECONNRESET", "ECONNABORTED", "ECONNREFUSED", "ENETRESET", "ENETUNREACH", "EHOSTUNREACH"):
            if hasattr(errno, name):
                cases.append((name, OSError(getattr(errno, name), name), True))
        for label, error, transient in cases:
            with self.subTest(error=label), tempfile.TemporaryDirectory() as directory:
                output = Path(directory)
                response = io.BytesIO(payload)

                def before_retry(_seconds: int) -> None:
                    self.assertFalse((output / ".test.pptx.download").exists())
                    body_error = error.reason if isinstance(error, urllib.error.URLError) and isinstance(error.reason, urllib.error.HTTPError) else error
                    if isinstance(body_error, urllib.error.HTTPError):
                        self.assertTrue(body_error.fp.closed)

                with (patch.object(fetch_pptx_corpus.urllib.request, "urlopen", side_effect=[error, response]) as opened,
                      patch("time.sleep", side_effect=before_retry) as sleep,
                      contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO())):
                    if transient:
                        fetch_pptx_corpus.fetch(output, [entry])
                        self.assertEqual((output / entry[0]).read_bytes(), payload)
                    else:
                        with self.assertRaises(type(error)) as raised:
                            fetch_pptx_corpus.fetch(output, [entry])
                        self.assertIs(raised.exception, error)
                        self.assertFalse((output / entry[0]).exists())
                self.assertEqual(opened.call_count, 2 if transient else 1)
                self.assertEqual([call.args for call in sleep.call_args_list], [(1,)] if transient else [])
                self.assertFalse((output / ".test.pptx.download").exists())
                if isinstance(error, urllib.error.HTTPError):
                    self.assertTrue(error.fp.closed)
                if not response.closed:
                    response.close()

    def test_presentation_corpus_fetcher_exhausts_three_attempts_without_publication(self) -> None:
        import urllib.error

        payload = b"expected"
        entry = ("test.pptx", "producer", hashlib.sha256(payload).hexdigest(), "https://example.com/test.pptx")
        errors = [urllib.error.URLError(TimeoutError(f"timeout {i}")) for i in (1, 2, 3)]
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            destination = output / entry[0]
            destination.write_bytes(b"old destination")
            temporary = output / ".test.pptx.download"

            def observe_delay(_seconds: int) -> None:
                self.assertFalse(temporary.exists())
                self.assertEqual(destination.read_bytes(), b"old destination")

            with (patch.object(fetch_pptx_corpus.urllib.request, "urlopen", side_effect=errors) as opened,
                  patch("time.sleep", side_effect=observe_delay) as sleep,
                  contextlib.redirect_stderr(io.StringIO()) as failures):
                with self.assertRaises(urllib.error.URLError) as raised:
                    fetch_pptx_corpus.fetch(output, [entry])
            self.assertIs(raised.exception, errors[-1])
            self.assertEqual(opened.call_count, 3)
            self.assertEqual([call.args for call in sleep.call_args_list], [(1,), (2,)])
            self.assertEqual(destination.read_bytes(), b"old destination")
            self.assertFalse(temporary.exists())
            self.assertEqual(len(failures.getvalue().splitlines()), 3)
            for attempt in (1, 2, 3):
                self.assertIn(f"test.pptx attempt {attempt}/3", failures.getvalue())
                self.assertIn(f"timeout {attempt}", failures.getvalue())

    def test_presentation_corpus_fetcher_keeps_integrity_and_local_failures_terminal(self) -> None:
        import urllib.error

        payload = b"complete pinned bytes"
        entry = ("test.pptx", "producer", hashlib.sha256(payload).hexdigest(), "https://example.com/test.pptx")
        for downloaded in (b"wrong bytes", payload[:4]):
            with self.subTest(integrity=downloaded), tempfile.TemporaryDirectory() as directory:
                output = Path(directory)
                destination = output / entry[0]
                destination.write_bytes(b"old")
                with (patch.object(fetch_pptx_corpus.urllib.request, "urlopen", return_value=io.BytesIO(downloaded)) as opened,
                      patch("time.sleep") as sleep,
                      self.assertRaisesRegex(ValueError, "digest mismatch")):
                    fetch_pptx_corpus.fetch(output, [entry])
                self.assertEqual(opened.call_count, 1)
                sleep.assert_not_called()
                self.assertEqual(destination.read_bytes(), b"old")
                self.assertFalse((output / ".test.pptx.download").exists())

        for fault in ("open", "write", "close", "digest", "replace", "unlink", "error-close", "response-close"):
            with self.subTest(local=fault), tempfile.TemporaryDirectory() as directory:
                output = Path(directory)
                destination = output / entry[0]
                destination.write_bytes(b"old")
                temporary = output / ".test.pptx.download"
                real_open, real_unlink, real_digest = Path.open, Path.unlink, fetch_pptx_corpus.file_digest

                class LocalWriter:
                    def __init__(self, stream: object) -> None:
                        self.stream = stream

                    def __enter__(self) -> LocalWriter:
                        return self

                    def write(self, data: bytes) -> int:
                        if fault == "write":
                            raise TimeoutError("local write")
                        return self.stream.write(data)

                    def __exit__(self, *_args: object) -> None:
                        self.stream.close()
                        if fault == "close":
                            raise TimeoutError("local close")

                def open_file(path: Path, mode: str = "r", *args: object, **kwargs: object) -> object:
                    if path == temporary and mode == "xb":
                        if fault == "open":
                            raise TimeoutError("local open")
                        return LocalWriter(real_open(path, mode, *args, **kwargs))
                    return real_open(path, mode, *args, **kwargs)

                def digest_file(path: Path) -> str:
                    if path == temporary and fault == "digest":
                        raise TimeoutError("local digest")
                    return real_digest(path)

                def unlink_file(path: Path, *args: object, **kwargs: object) -> None:
                    if path == temporary and fault == "unlink":
                        raise TimeoutError("local unlink")
                    return real_unlink(path, *args, **kwargs)

                with contextlib.ExitStack() as patches:
                    if fault == "error-close":
                        transport_error = urllib.error.HTTPError(entry[3], 503, "status", {}, io.BytesIO(b"error"))
                        patches.enter_context(patch.object(transport_error, "close", side_effect=TimeoutError("local error-close")))
                    else:
                        transport_error = urllib.error.URLError(TimeoutError("transport"))
                    class CloseFailure(io.BytesIO):
                        def close(self) -> None:
                            was_closed = self.closed
                            super().close()
                            if not was_closed:
                                raise TimeoutError("local response-close")

                    response = CloseFailure(payload) if fault == "response-close" else io.BytesIO(payload)
                    opened = patches.enter_context(patch.object(fetch_pptx_corpus.urllib.request, "urlopen",
                        side_effect=transport_error) if fault in ("unlink", "error-close") else
                        patch.object(fetch_pptx_corpus.urllib.request, "urlopen", return_value=response))
                    sleep = patches.enter_context(patch("time.sleep"))
                    patches.enter_context(patch.object(Path, "open", open_file))
                    patches.enter_context(patch.object(Path, "unlink", unlink_file))
                    patches.enter_context(patch.object(fetch_pptx_corpus, "file_digest", digest_file))
                    if fault == "replace":
                        patches.enter_context(patch.object(fetch_pptx_corpus.os, "replace", side_effect=TimeoutError("local replace")))
                    patches.enter_context(contextlib.redirect_stderr(io.StringIO()))
                    with self.assertRaisesRegex(TimeoutError, f"local {fault}"):
                        fetch_pptx_corpus.fetch(output, [entry])
                    self.assertEqual(opened.call_count, 0 if fault == "open" else 1)
                    sleep.assert_not_called()
                self.assertEqual(destination.read_bytes(), b"old")
                if fault == "error-close":
                    transport_error.close()
                if fault == "unlink":
                    self.assertTrue(temporary.exists())
                    real_unlink(temporary)
                self.assertFalse(temporary.exists())

    def test_presentation_corpus_fetcher_preserves_cache_and_foreign_downloads(self) -> None:
        payload = b"cached pinned bytes"
        entry = ("test.pptx", "producer", hashlib.sha256(payload).hexdigest(), "https://example.com/test.pptx")
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            destination = output / entry[0]
            destination.write_bytes(payload)
            foreign = output / ".test.pptx.download"
            with (patch.object(fetch_pptx_corpus.urllib.request, "urlopen") as opened,
                  patch("time.sleep") as sleep, contextlib.redirect_stdout(io.StringIO())):
                fetch_pptx_corpus.fetch(output, [entry])
                opened.assert_not_called()
                sleep.assert_not_called()
                foreign.write_bytes(b"foreign preexisting")
                with self.assertRaisesRegex(ValueError, "unmanifested"):
                    fetch_pptx_corpus.fetch(output, [entry])
                self.assertEqual(foreign.read_bytes(), b"foreign preexisting")
                opened.assert_not_called()
            foreign.unlink()
            destination.write_bytes(b"old destination")
            real_open = Path.open

            def collide(path: Path, mode: str = "r", *args: object, **kwargs: object) -> object:
                if path == foreign and mode == "xb":
                    with real_open(path, "wb") as stream:
                        stream.write(b"foreign concurrent creator")
                return real_open(path, mode, *args, **kwargs)

            with (patch.object(Path, "open", collide),
                  patch.object(fetch_pptx_corpus.urllib.request, "urlopen") as opened,
                  patch("time.sleep") as sleep, self.assertRaises(FileExistsError)):
                fetch_pptx_corpus.fetch(output, [entry])
            opened.assert_not_called()
            sleep.assert_not_called()
            self.assertEqual(destination.read_bytes(), b"old destination")
            self.assertEqual(foreign.read_bytes(), b"foreign concurrent creator")

    def test_presentation_corpus_manifest_and_final_verification_stay_pinned(self) -> None:
        entries = fetch_pptx_corpus.load_manifest(fetch_pptx_corpus.MANIFEST)
        self.assertEqual(len(entries), 50)
        self.assertTrue(all(row[3].startswith("https://") for row in entries))
        payload = b"verified"
        entry = ("test.pptx", "producer", hashlib.sha256(payload).hexdigest(), "https://example.com/test.pptx")
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory)
            with self.assertRaisesRegex(ValueError, "missing"):
                fetch_pptx_corpus.verify_directory(output, [entry])
            (output / entry[0]).write_bytes(payload)
            fetch_pptx_corpus.verify_directory(output, [entry])
            (output / "extra.pptx").write_bytes(b"extra")
            with self.assertRaisesRegex(ValueError, "unmanifested"):
                fetch_pptx_corpus.verify_directory(output, [entry])
            (output / "extra.pptx").unlink()
            (output / entry[0]).write_bytes(b"wrong")
            with self.assertRaisesRegex(ValueError, "digest mismatch"):
                fetch_pptx_corpus.verify_directory(output, [entry])

    def test_word_corpus_fetcher_verifies_every_checksum_and_refuses_a_mismatch(
        self,
    ) -> None:
        content = {
            category: f"{category} content".encode()
            for category in sorted(fetch_docx_corpus.EXPECTED_CATEGORIES)
        }
        entries = [
            (
                f"{category}.docx",
                category,
                "test-producer",
                "Apache-2.0",
                fetch_docx_corpus.LICENCE_URLS["Apache-2.0"],
                hashlib.sha256(content[category]).hexdigest(),
                f"https://example.com/{category}.docx",
            )
            for category in sorted(fetch_docx_corpus.EXPECTED_CATEGORIES)
        ]
        with tempfile.TemporaryDirectory(dir=workflow.REPO) as directory:
            corpus = Path(directory)
            for entry in entries:
                (corpus / entry[0]).write_bytes(content[entry[1]])
            fetch_docx_corpus.verify_directory(corpus, entries)
            for entry in entries:
                source = corpus / entry[0]
                source.write_bytes(b"changed")
                with self.subTest(checksum=entry[0]), self.assertRaisesRegex(
                    ValueError, "digest mismatch"
                ):
                    fetch_docx_corpus.verify_directory(corpus, entries)
                source.write_bytes(content[entry[1]])

            destination = corpus / entries[-1][0]
            destination.write_bytes(b"stale")
            temporary = corpus / f".{entries[-1][0]}.download"
            with contextlib.redirect_stdout(io.StringIO()):
                with patch.object(
                    fetch_docx_corpus.urllib.request,
                    "urlopen",
                    return_value=io.BytesIO(b"wrong download"),
                ), self.assertRaisesRegex(ValueError, "digest mismatch"):
                    fetch_docx_corpus.fetch(corpus, entries)
            self.assertEqual(destination.read_bytes(), b"stale")
            self.assertFalse(temporary.exists())

    def test_word_corpus_fetcher_retries_service_unavailable(self) -> None:
        from urllib.error import HTTPError

        payload = b"pinned DOCX"
        url = "https://example.com/pinned.docx"
        entry = (
            "pinned.docx",
            "report",
            "fixture",
            "Apache-2.0",
            fetch_docx_corpus.LICENCE_URLS["Apache-2.0"],
            hashlib.sha256(payload).hexdigest(),
            url,
        )
        for statuses, succeeds, attempts in [
            ((503, 503), True, 3),
            ((503, 503, 503), False, 3),
            ((404,), False, 1),
        ]:
            errors = [
                HTTPError(url, status, "fixture response", None, io.BytesIO())
                for status in statuses
            ]
            with self.subTest(statuses=statuses), tempfile.TemporaryDirectory() as directory:
                output = Path(directory)
                responses = [*errors, io.BytesIO(payload)]
                with patch.object(
                    fetch_docx_corpus.urllib.request, "urlopen", side_effect=responses
                ) as opened, patch("time.sleep"):
                    if succeeds:
                        fetch_docx_corpus.fetch(output, [entry])
                        self.assertEqual((output / entry[0]).read_bytes(), payload)
                    else:
                        with self.assertRaises(HTTPError):
                            fetch_docx_corpus.fetch(output, [entry])
                        self.assertEqual(list(output.iterdir()), [])
                    self.assertEqual(opened.call_count, attempts)

    def test_word_corpus_fetcher_refuses_missing_extra_and_unlicensed_inputs(
        self,
    ) -> None:
        header = (
            "path\tcategory\tproducer\tlicence\tlicence_url\tsha256\turl\n"
        )
        lines = [
            "\t".join(
                (
                    f"{category}.docx",
                    category,
                    "test-producer",
                    "Apache-2.0",
                    fetch_docx_corpus.LICENCE_URLS["Apache-2.0"],
                    hashlib.sha256(category.encode()).hexdigest(),
                    f"https://example.com/{category}.docx",
                )
            )
            for category in sorted(fetch_docx_corpus.EXPECTED_CATEGORIES)
        ]
        valid = header + "\n".join(lines) + "\n"
        with tempfile.TemporaryDirectory(dir=workflow.REPO) as directory:
            root = Path(directory)
            manifest = root / "manifest.tsv"
            manifest.write_text(valid, encoding="utf-8")
            entries = fetch_docx_corpus.load_manifest(manifest)

            corpus = root / "corpus"
            corpus.mkdir()
            for entry in entries:
                (corpus / entry[0]).write_bytes(entry[1].encode())
            (corpus / entries[0][0]).unlink()
            with self.assertRaisesRegex(ValueError, "corpus is missing"):
                fetch_docx_corpus.verify_directory(corpus, entries)
            (corpus / entries[0][0]).write_bytes(entries[0][1].encode())
            (corpus / "extra.docx").write_bytes(b"extra")
            with self.assertRaisesRegex(ValueError, "unmanifested files"):
                fetch_docx_corpus.verify_directory(corpus, entries)

            mutations = {
                "unsafe": valid.replace("business-letter.docx", "../unsafe.docx", 1),
                "unlicensed": valid.replace("Apache-2.0", "GPL-3.0-only", 1),
                "incomplete": valid.replace("\tmulti-script\t", "\treport\t", 1),
                "insecure-source": valid.replace(
                    "https://example.com/business-letter.docx",
                    "http://example.com/business-letter.docx",
                    1,
                ),
                "unapproved-licence-url": valid.replace(
                    fetch_docx_corpus.LICENCE_URLS["Apache-2.0"],
                    "https://example.com/LICENSE",
                    1,
                ),
            }
            for label, mutated in mutations.items():
                with self.subTest(mutation=label):
                    manifest.write_text(mutated, encoding="utf-8")
                    with self.assertRaises(ValueError):
                        fetch_docx_corpus.load_manifest(manifest)

    def test_workspace_test_jobs_fetch_the_pinned_word_corpus(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        for job_name in ("test", "msrv"):
            with self.subTest(job=job_name):
                job = self.yaml_block(ci, f"  {job_name}:")
                fetch = self.yaml_step(job, "Fetch pinned Word corpus")
                self.assertEqual(
                    self.yaml_direct_lines(fetch, 8),
                    ("run: python3 scripts/fetch_docx_corpus.py",),
                )
                test_steps = tuple(
                    step
                    for step in self.yaml_steps(job)
                    if "cargo test --workspace" in step
                )
                self.assertEqual(len(test_steps), 1)
                self.assertLess(job.index(fetch), job.index(test_steps[0]))
                self.assertNotIn("continue-on-error", fetch)

    def test_python_binding_ci_pins_the_deck_viewer(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        job = self.yaml_block(ci, "  python-bindings:")
        self.assert_python_pr_job_contract(ci)
        viewer = self.yaml_step(job, "Install pinned LibreOffice 26.2.5.2")
        for name, changed in {
            "missing": "",
            "wrong-matrix-cell": viewer.replace("== 'rpptx'", "== 'rdocx'"),
            "skip": viewer.replace("== 'rpptx'", "== 'never'"),
            "swallow-failure": viewer.replace(
                "        shell: bash\n",
                "        continue-on-error: true\n        shell: bash\n",
            ),
            "early-success": viewer.replace(
                "        run: |\n", "        run: |\n          exit 0\n"
            ),
            "unpin-digest": viewer.replace(
                "c99fb4fe574437fc4cb820a4ca15271bca325920861f7139858b36d7f9df78ad",
                "unreviewed",
            ),
            "comment-out-digest-check": viewer.replace(
                '"$archive" | shasum -a 256 --check',
                '"$archive" # | shasum -a 256 --check',
            ),
        }.items():
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_python_pr_job_contract(ci.replace(viewer, changed, 1))

    def test_python_pr_job_rejects_failure_swallowing_and_incomplete_cells(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_python_pr_job_contract(ci)
        python_job = self.yaml_block(ci, "  python-bindings:")

        def mutate_job(old: str, new: str) -> str:
            self.assertIn(old, python_job)
            return ci.replace(python_job, python_job.replace(old, new, 1), 1)

        report = self.yaml_step(python_job, "Validate retained compatibility report contracts")
        mutations = {
            "missing-compatibility-contract-step": ci.replace(report, "", 1),
            "wrong-compatibility-matrix-cell": ci.replace(report, report.replace("== 'rdocx'", "== 'rpptx'"), 1),
            "narrowed-compatibility-contracts": ci.replace(report, report.replace("CompatibilityReportTests", "CompatibilityReportTests.test_assertion_exits_do_not_manufacture_correct_file_credit"), 1),
            "swallowed-compatibility-contract-failure": ci.replace(report, report.replace("        if:", "        continue-on-error: true\n        if:"), 1),
            "missing-pull-request-trigger": ci.replace(
                "  pull_request:\n", "", 1
            ),
            "commented-pull-request-trigger": ci.replace(
                "  pull_request:\n", "  # pull_request:\n", 1
            ),
            "root-contents-write": ci.replace(
                "  contents: read\n", "  contents: write\n", 1
            ),
            "root-contents-write-with-required-comment": ci.replace(
                "  contents: read\n",
                "  contents: write # contents: read\n",
                1,
            ),
            "root-id-token-write": ci.replace(
                "  contents: read\n",
                "  contents: read\n  id-token: write\n",
                1,
            ),
            "job-if-false": ci.replace(
                "    name: Python bindings (${{ matrix.package.distribution }})\n",
                "    name: Python bindings (${{ matrix.package.distribution }})\n"
                "    if: false\n",
                1,
            ),
            "job-if-true": ci.replace(
                "    name: Python bindings (${{ matrix.package.distribution }})\n",
                "    name: Python bindings (${{ matrix.package.distribution }})\n"
                "    if: true\n",
                1,
            ),
            "job-pytest-collect-only-environment": ci.replace(
                "    runs-on: macos-26\n",
                "    runs-on: macos-26\n"
                "    env:\n"
                "      PYTEST_ADDOPTS: --collect-only\n",
                1,
            ),
            "root-pytest-collect-only-environment": ci.replace(
                "env:\n  CARGO_TERM_COLOR: always\n",
                "env:\n"
                "  CARGO_TERM_COLOR: always\n"
                "  PYTEST_ADDOPTS: --collect-only\n",
                1,
            ),
            "missing-rpptx-cell": ci.replace(
                '          - { distribution: rpptx, crate: rpptx-py, oracle: "python-pptx==1.0.2" }\n',
                "",
                1,
            ),
            "cancel-other-package-on-failure": ci.replace(
                "fail-fast: false", "fail-fast: true", 1
            ),
            "unversioned-pytest": mutate_job("pytest==9.1.1", "pytest"),
            "wrong-python-version": mutate_job(
                'python-version: "3.12.9"', 'python-version: "3.13"'
            ),
            "wrong-rdocx-oracle": ci.replace(
                "python-docx==1.2.0", "python-docx==1.1.2", 1
            ),
            "missing-develop": ci.replace(
                "maturin develop --locked", "maturin --version", 1
            ),
            "single-test-file": ci.replace(
                '"crates/${{ matrix.package.crate }}/tests"',
                '"crates/${{ matrix.package.crate }}/tests/test_core.py"',
                1,
            ),
            "continue-on-error": ci.replace(
                "      - name: Run full Python binding suite\n",
                "      - name: Run full Python binding suite\n        continue-on-error: true\n",
                1,
            ),
            "continue-on-error-false": ci.replace(
                "      - name: Run full Python binding suite\n",
                "      - name: Run full Python binding suite\n"
                "        continue-on-error: false\n",
                1,
            ),
            "pytest-if-false": ci.replace(
                "      - name: Run full Python binding suite\n",
                "      - name: Run full Python binding suite\n"
                "        if: false\n",
                1,
            ),
            "pytest-if-true": ci.replace(
                "      - name: Run full Python binding suite\n",
                "      - name: Run full Python binding suite\n"
                "        if: true\n",
                1,
            ),
            "pytest-step-environment": ci.replace(
                "      - name: Run full Python binding suite\n",
                "      - name: Run full Python binding suite\n"
                "        env:\n"
                "          PYTEST_ADDOPTS: --collect-only\n",
                1,
            ),
            "successful-pytest-fallback": ci.replace(
                '"$binding_python" -m pytest "crates/${{ matrix.package.crate }}/tests"',
                '"$binding_python" -m pytest "crates/${{ matrix.package.crate }}/tests" || true',
                1,
            ),
            "wrong-checkout-sha": mutate_job(
                "de0fac2e4500dabe0009e67214ff5f5447ce83dd",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-checkout-sha-with-required-comment": mutate_job(
                "actions/checkout@de0fac2e4500dabe0009e67214ff5f5447ce83dd # v6.0.2",
                "actions/checkout@0000000000000000000000000000000000000000 "
                "# v6.0.2 de0fac2e4500dabe0009e67214ff5f5447ce83dd",
            ),
            "checkout-ref-input": mutate_job(
                "      - uses: actions/checkout@"
                "de0fac2e4500dabe0009e67214ff5f5447ce83dd # v6.0.2\n",
                "      - uses: actions/checkout@"
                "de0fac2e4500dabe0009e67214ff5f5447ce83dd # v6.0.2\n"
                "        with:\n"
                "          ref: main\n",
            ),
            "wrong-rust-toolchain-sha": ci.replace(
                "4360b52568e2003a75bf9bc1d59f33a8e3fc893c",
                "0000000000000000000000000000000000000000",
                1,
            ),
            "rust-toolchain-input": ci.replace(
                "      - uses: dtolnay/rust-toolchain@"
                "4360b52568e2003a75bf9bc1d59f33a8e3fc893c # stable\n",
                "      - uses: dtolnay/rust-toolchain@"
                "4360b52568e2003a75bf9bc1d59f33a8e3fc893c # stable\n"
                "        with:\n"
                "          toolchain: nightly\n",
                1,
            ),
            "wrong-rust-cache-sha": ci.replace(
                "c19371144df3bb44fab255c43d04cbc2ab54d1c4",
                "0000000000000000000000000000000000000000",
                1,
            ),
            "rust-cache-input": ci.replace(
                "      - uses: Swatinem/rust-cache@"
                "c19371144df3bb44fab255c43d04cbc2ab54d1c4 # v2.9.1\n",
                "      - uses: Swatinem/rust-cache@"
                "c19371144df3bb44fab255c43d04cbc2ab54d1c4 # v2.9.1\n"
                "        with:\n"
                "          workspaces: crates/rdocx-py\n",
                1,
            ),
            "wrong-setup-python-sha": mutate_job(
                "a309ff8b426b58ec0e2a45f0f869d46889d02405",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-setup-python-sha-with-required-comment": mutate_job(
                "actions/setup-python@"
                "a309ff8b426b58ec0e2a45f0f869d46889d02405 # v6.2.0",
                "actions/setup-python@"
                "0000000000000000000000000000000000000000 "
                "# v6.2.0 a309ff8b426b58ec0e2a45f0f869d46889d02405",
            ),
            "setup-python-extra-input": mutate_job(
                '          python-version: "3.12.9"\n',
                '          python-version: "3.12.9"\n'
                '          architecture: "x64"\n',
            ),
            "setup-python-comment-smuggled-version": mutate_job(
                '          python-version: "3.12.9"\n',
                '          python-version: "3.13" # python-version: "3.12.9"\n',
            ),
            "missing-rpptx-exclusion": ci.replace(
                "--exclude rdocx-py --exclude rpptx-py",
                "--exclude rdocx-py",
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_python_pr_job_contract(mutated)

    def assert_wasm_pr_job_contract(self, ci: str) -> None:
        triggers = self.yaml_block(ci, "on:")
        trigger_keys = tuple(
            line.split(":", 1)[0]
            for line in self.yaml_direct_lines(triggers, 2)
        )
        self.assertEqual(trigger_keys, ("push", "pull_request", "workflow_dispatch", "schedule"))
        pull_request = self.yaml_block(triggers, "  pull_request:")
        self.assertEqual(self.yaml_direct_lines(pull_request, 4), ())

        root_permissions = self.yaml_block(ci, "permissions:")
        self.assertEqual(
            self.yaml_direct_lines(root_permissions, 2),
            ("contents: read",),
        )
        operative_ci = self.operative_lines(ci)
        self.assert_semver_ci_signer_write_scope(ci)
        self.assertFalse(any("write-all" in line for line in operative_ci))

        job = self.yaml_block(ci, "  wasm:")
        self.assertFalse(any("id-token:" in line or "attestations: write" in line for line in self.operative_lines(job)))
        self.assertEqual(
            self.yaml_direct_lines(job, 4),
            (
                "needs: changes",
                "if: needs.changes.outputs.wasm == 'true'",
                "name: WASM",
                "runs-on: ubuntu-latest",
                "steps:",
            ),
        )
        self.assertFalse(
            any("continue-on-error:" in line for line in self.operative_lines(job))
        )

        steps = self.yaml_steps(job)
        identities = tuple(
            self.yaml_step_identity(step, position)
            for position, step in enumerate(steps)
        )
        self.assertEqual(
            identities,
            (
                "step:0",
                "step:1",
                "step:2",
                "Set up Node 24.11.1",
                "Install wasm-pack 0.15.0",
                "Install wasm-opt 125",
                "Check WASM targets",
                "Run WASM Node tests",
                "Build and install local WASM packages",
            ),
        )

        action_contract = (
            (
                steps[0],
                "actions/checkout@de0fac2e4500dabe0009e67214ff5f5447ce83dd",
            ),
            (
                steps[1],
                "dtolnay/rust-toolchain@4360b52568e2003a75bf9bc1d59f33a8e3fc893c",
            ),
            (
                steps[2],
                "Swatinem/rust-cache@c19371144df3bb44fab255c43d04cbc2ab54d1c4",
            ),
        )
        for action_step, expected_action in action_contract:
            self.assertEqual(self.yaml_step_actions(action_step), (expected_action,))

        rust_inputs = self.yaml_block(steps[1], "        with:")
        self.assertEqual(
            self.yaml_direct_lines(rust_inputs, 10),
            ("targets: wasm32-unknown-unknown",),
        )
        self.assertEqual(self.yaml_direct_lines(steps[0], 8), ())
        self.assertEqual(self.yaml_direct_lines(steps[2], 8), ())

        node = self.yaml_step(job, "Set up Node 24.11.1")
        self.assertEqual(
            self.yaml_step_actions(node),
            (
                "actions/setup-node@"
                "249970729cb0ef3589644e2896645e5dc5ba9c38",
            ),
        )
        self.assertEqual(
            self.yaml_direct_lines(node, 8),
            (
                "uses: actions/setup-node@"
                "249970729cb0ef3589644e2896645e5dc5ba9c38",
                "with:",
            ),
        )
        node_inputs = self.yaml_block(node, "        with:")
        self.assertEqual(
            self.yaml_direct_lines(node_inputs, 10),
            ('node-version: "24.11.1"',),
        )

        install = self.yaml_step(job, "Install wasm-pack 0.15.0")
        install_optimizer = self.yaml_step(job, "Install wasm-opt 125")
        checks = self.yaml_step(job, "Check WASM targets")
        node_tests = self.yaml_step(job, "Run WASM Node tests")
        packages = self.yaml_step(job, "Build and install local WASM packages")
        for command_step in (install, install_optimizer, checks, node_tests, packages):
            self.assertEqual(
                self.yaml_direct_lines(command_step, 8),
                ("shell: bash", "run: |"),
            )
        install_lines = self.yaml_run_lines(install)
        optimizer_lines = self.yaml_run_lines(install_optimizer)
        check_lines = self.yaml_run_lines(checks)
        node_test_lines = self.yaml_run_lines(node_tests)
        self.assertEqual(
            install_lines,
            ("cargo install wasm-pack --version 0.15.0 --locked",),
        )
        self.assertEqual(
            optimizer_lines,
            (
                'binaryen_archive="${RUNNER_TEMP}/binaryen-version_125-x86_64-linux.tar.gz"',
                'binaryen_root="${RUNNER_TEMP}/binaryen-version_125"',
                "curl --fail --location --silent --show-error "
                '"https://github.com/WebAssembly/binaryen/releases/download/'
                'version_125/binaryen-version_125-x86_64-linux.tar.gz" '
                '--output "$binaryen_archive"',
                'echo "7c3bc16599c8274a04d34a504fe4be2047884f900e0e2da2f6fb9cd667183be4  '
                '$binaryen_archive" | sha256sum --check',
                'mkdir -p "$binaryen_root"',
                'tar --extract --gzip --file "$binaryen_archive" --directory '
                '"$binaryen_root" --strip-components=1',
                'echo "$binaryen_root/bin" >> "$GITHUB_PATH"',
                'test "$("$binaryen_root/bin/wasm-opt" --version)" = '
                '"wasm-opt version 125 (version_125)"',
            ),
        )
        self.assertEqual(
            check_lines,
            (
                "cargo check --locked --target wasm32-unknown-unknown -p rdocx-wasm",
                "cargo check --locked --target wasm32-unknown-unknown -p rpptx-wasm",
            ),
        )
        self.assertEqual(
            node_test_lines,
            (
                "wasm-pack test --node crates/rdocx-wasm",
                "wasm-pack test --node --release crates/rdocx-wasm",
                "wasm-pack test --node crates/rpptx-wasm",
            ),
        )
        self.assert_no_success_short_circuit(
            install_lines + optimizer_lines + check_lines + node_test_lines
        )
        package_lines = self.yaml_run_lines(packages)
        for expected in (
            'package_root="${RUNNER_TEMP}/wasm-packages"',
            'tarball_root="${RUNNER_TEMP}/wasm-tarballs"',
            'npm_cache="${RUNNER_TEMP}/npm-cache"',
            "wasm-pack build --target web --scope tensorbee-io --release "
            '--out-dir "$package_root/rdocx-wasm" crates/rdocx-wasm --locked',
            "wasm-pack build --target web --scope tensorbee-io --release "
            '--out-dir "$package_root/rpptx-wasm" crates/rpptx-wasm --locked',
            'python3 scripts/sprint_workflow.py stage-npm-package rdocx "$package_root/rdocx-wasm"',
            'python3 scripts/sprint_workflow.py stage-npm-package rpptx "$package_root/rpptx-wasm"',
            'verify_package "$package_root/rdocx-wasm" "@tensorbee-io/rdocx-wasm" '
            '"0.19.0" "rdocx_wasm" "v0.19.0"',
            'verify_package "$package_root/rpptx-wasm" "@tensorbee-io/rpptx-wasm" '
            '"0.17.1" "rpptx_wasm" "rpptx-v0.17.1"',
            'python3 scripts/sprint_workflow.py npm-release-artifacts "$tag" "$stage_tarball_dir"',
            "npm install --prefix \"$consumer_root\" --cache \"$npm_cache\" "
            "--ignore-scripts --no-audit --no-fund --package-lock=false "
            '"$tarball_root/$tarball"',
        ):
            self.assertEqual(package_lines.count(expected), 1, expected)
        self.assertIn(
            'npm pack "$package_dir" --cache "$npm_cache" --ignore-scripts '
            '--pack-destination "$stage_tarball_dir"',
            packages,
        )
        self.assertIn('from "@tensorbee-io/rdocx-wasm"', packages)
        self.assertIn('from "@tensorbee-io/rpptx-wasm"', packages)
        self.assertIn('consumer_root="$(mktemp -d ', packages)
        self.assertIn('manifest.name !== expectedName', packages)
        self.assertIn('manifest.version !== expectedVersion', packages)
        self.assertIn('${stem}_bg.wasm', packages)
        self.assertIn('${stem}.js', packages)
        self.assertIn('${stem}.d.ts', packages)
        self.assertIn('"node.mjs"', packages)
        forbidden = (
            "npm publish",
            "npm login",
            "npm adduser",
            "npm token",
            "wasm-pack publish",
            "NODE_AUTH_TOKEN",
            "NPM_TOKEN",
            "--registry",
            "id-token:",
            "git tag",
            "gh release",
        )
        operative_job = "\n".join(self.operative_lines(job))
        for command in forbidden:
            self.assertNotIn(command, operative_job)
        self.assert_no_success_short_circuit(package_lines)
        self.assertNotIn("|| true", job)
        self.assertNotIn("set +e", job)

    def assert_wasm_optimizer_metadata_contract(
        self, manifest_overrides: dict[str, str] | None = None
    ) -> None:
        manifest_overrides = manifest_overrides or {}
        expected = {
            "wasm-opt": [
                "-Oz",
                "--enable-bulk-memory",
                "--enable-nontrapping-float-to-int",
            ]
        }
        for member in ("crates/rdocx-wasm", "crates/rpptx-wasm"):
            manifest = tomllib.loads(
                manifest_overrides.get(
                    member,
                    (workflow.REPO / member / "Cargo.toml").read_text(
                        encoding="utf-8"
                    ),
                )
            )
            wasm_pack = manifest["package"].get("metadata", {}).get("wasm-pack", {})
            release = wasm_pack.get("profile", {}).get("release")
            self.assertEqual(
                release,
                expected,
                member,
            )

    def test_wasm_pr_job_checks_both_targets_and_runs_node_tests(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_wasm_pr_job_contract(ci)

    def test_wasm_packages_use_the_reviewed_release_optimizer(self) -> None:
        self.assert_wasm_optimizer_metadata_contract()

    def test_wasm_package_contract_rejects_optimizer_mutations(self) -> None:
        for member in ("crates/rdocx-wasm", "crates/rpptx-wasm"):
            manifest = (workflow.REPO / member / "Cargo.toml").read_text(
                encoding="utf-8"
            )
            mutations = {
                "missing-bulk-memory": manifest.replace(
                    '["-Oz", "--enable-bulk-memory", '
                    '"--enable-nontrapping-float-to-int"]',
                    '["-Oz", "--enable-nontrapping-float-to-int"]',
                    1,
                ),
                "missing-nontrapping-float-to-int": manifest.replace(
                    '["-Oz", "--enable-bulk-memory", '
                    '"--enable-nontrapping-float-to-int"]',
                    '["-Oz", "--enable-bulk-memory"]',
                    1,
                ),
                "wrong-size-level": manifest.replace(
                    '["-Oz", "--enable-bulk-memory", '
                    '"--enable-nontrapping-float-to-int"]',
                    '["-Os", "--enable-bulk-memory", '
                    '"--enable-nontrapping-float-to-int"]',
                    1,
                ),
            }
            for name, mutated in mutations.items():
                self.assertNotEqual(mutated, manifest, f"{member}:{name}")
                with self.subTest(member=member, name=name), self.assertRaises(
                    AssertionError
                ):
                    self.assert_wasm_optimizer_metadata_contract({member: mutated})

    def assert_wasm_setup_node_provenance_contract(
        self, ci: str, testing_hld: str
    ) -> None:
        reviewed_sha = "249970729cb0ef3589644e2896645e5dc5ba9c38"
        reviewed_tag = "v6.5.0"
        job = self.yaml_block(ci, "  wasm:")
        provenance_line = (
            f"        uses: actions/setup-node@{reviewed_sha} # {reviewed_tag}"
        )
        self.assertEqual(job.count(provenance_line), 1)
        self.assertIn(f"setup-node {reviewed_tag}", testing_hld)
        self.assertNotIn("setup-node v6.1.0", testing_hld)

    def test_wasm_setup_node_provenance_matches_the_testing_hld(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        testing_hld = (workflow.REPO / "docs/hld/12-testing-strategy.md").read_text(
            encoding="utf-8"
        )
        self.assert_wasm_setup_node_provenance_contract(ci, testing_hld)

        mutations = {
            "stale-workflow-comment": (
                ci.replace(
                    "249970729cb0ef3589644e2896645e5dc5ba9c38 # v6.5.0",
                    "249970729cb0ef3589644e2896645e5dc5ba9c38 # v6.1.0",
                    1,
                ),
                testing_hld,
            ),
            "stale-hld-label": (
                ci,
                testing_hld.replace("setup-node v6.5.0", "setup-node v6.1.0", 1),
            ),
        }
        for name, (mutated_ci, mutated_hld) in mutations.items():
            self.assertTrue(
                mutated_ci != ci or mutated_hld != testing_hld,
                name,
            )
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_wasm_setup_node_provenance_contract(
                    mutated_ci, mutated_hld
                )

    def test_wasm_pr_job_rejects_skipped_or_weakened_gates(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_wasm_pr_job_contract(ci)
        wasm_job = self.yaml_block(ci, "  wasm:")

        def mutate_job(old: str, new: str) -> str:
            self.assertIn(old, wasm_job)
            return ci.replace(wasm_job, wasm_job.replace(old, new, 1), 1)

        mutations = {
            "missing-pull-request-trigger": ci.replace(
                "  pull_request:\n", "", 1
            ),
            "commented-pull-request-trigger": ci.replace(
                "  pull_request:\n", "  # pull_request:\n", 1
            ),
            "root-contents-write": ci.replace(
                "  contents: read\n", "  contents: write\n", 1
            ),
            "root-id-token-write": ci.replace(
                "  contents: read\n",
                "  contents: read\n  id-token: write\n",
                1,
            ),
            "job-condition": mutate_job(
                "    name: WASM\n", "    name: WASM\n    if: true\n"
            ),
            "wrong-checkout-sha": mutate_job(
                "de0fac2e4500dabe0009e67214ff5f5447ce83dd",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-rust-toolchain-sha": mutate_job(
                "4360b52568e2003a75bf9bc1d59f33a8e3fc893c",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-rust-cache-sha": mutate_job(
                "c19371144df3bb44fab255c43d04cbc2ab54d1c4",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-setup-node-sha": mutate_job(
                "249970729cb0ef3589644e2896645e5dc5ba9c38",
                "0000000000000000000000000000000000000000",
            ),
            "wrong-node-version": mutate_job("24.11.1", "24"),
            "unlocked-wasm-pack-install": mutate_job(
                "cargo install wasm-pack --version 0.15.0 --locked",
                "cargo install wasm-pack --version 0.15.0",
            ),
            "floating-wasm-pack-version": mutate_job(
                "cargo install wasm-pack --version 0.15.0 --locked",
                "cargo install wasm-pack --locked",
            ),
            "wrong-wasm-opt-version": mutate_job(
                "binaryen-version_125-x86_64-linux.tar.gz",
                "binaryen-version_124-x86_64-linux.tar.gz",
            ),
            "wrong-wasm-opt-checksum": mutate_job(
                "7c3bc16599c8274a04d34a504fe4be2047884f900e0e2da2f6fb9cd667183be4",
                "0000000000000000000000000000000000000000000000000000000000000000",
            ),
            "missing-wasm-opt-version-check": mutate_job(
                '          test "$("$binaryen_root/bin/wasm-opt" --version)" = '
                '"wasm-opt version 125 (version_125)"\n',
                "",
            ),
            "unlocked-target-check": mutate_job(
                "cargo check --locked --target wasm32-unknown-unknown -p rdocx-wasm",
                "cargo check --target wasm32-unknown-unknown -p rdocx-wasm",
            ),
            "missing-rdocx-target-check": mutate_job(
                "          cargo check --locked --target wasm32-unknown-unknown -p rdocx-wasm\n",
                "",
            ),
            "missing-rpptx-target-check": mutate_job(
                "          cargo check --locked --target wasm32-unknown-unknown -p rpptx-wasm\n",
                "",
            ),
            "missing-rdocx-node-test": mutate_job(
                "          wasm-pack test --node crates/rdocx-wasm\n", ""
            ),
            "missing-rpptx-node-test": mutate_job(
                "          wasm-pack test --node crates/rpptx-wasm\n", ""
            ),
            "missing-node-runner": mutate_job(
                "wasm-pack test --node crates/rdocx-wasm",
                "wasm-pack test crates/rdocx-wasm",
            ),
            "listing-only-node-test": mutate_job(
                "wasm-pack test --node crates/rdocx-wasm",
                "wasm-pack test --node crates/rdocx-wasm -- --list",
            ),
            "check-condition": mutate_job(
                "      - name: Check WASM targets\n",
                "      - name: Check WASM targets\n        if: true\n",
            ),
            "node-test-condition": mutate_job(
                "      - name: Run WASM Node tests\n",
                "      - name: Run WASM Node tests\n        if: true\n",
            ),
            "continue-on-error": mutate_job(
                "      - name: Run WASM Node tests\n",
                "      - name: Run WASM Node tests\n"
                "        continue-on-error: true\n",
            ),
            "successful-fallback": mutate_job(
                "wasm-pack test --node crates/rdocx-wasm",
                "wasm-pack test --node crates/rdocx-wasm || true",
            ),
            "early-success": mutate_job(
                "        run: |\n"
                "          wasm-pack test --node crates/rdocx-wasm",
                "        run: |\n"
                "          exit 0\n"
                "          wasm-pack test --node crates/rdocx-wasm",
            ),
            "missing-rdocx-package": mutate_job(
                "          wasm-pack build --target web --scope tensorbee-io "
                "--release --out-dir \"$package_root/rdocx-wasm\" "
                "crates/rdocx-wasm --locked\n",
                "",
            ),
            "wrong-package-target": mutate_job(
                "wasm-pack build --target web",
                "wasm-pack build --target nodejs",
            ),
            "wrong-package-scope": mutate_job(
                "--scope tensorbee-io --release",
                "--scope other --release",
            ),
            "unlocked-package-build": mutate_job(
                "crates/rdocx-wasm --locked",
                "crates/rdocx-wasm",
            ),
            "missing-clean-install": mutate_job(
                "          npm install --prefix \"$consumer_root\" --cache "
                "\"$npm_cache\" --ignore-scripts --no-audit --no-fund "
                "--package-lock=false \"$tarball_root/$tarball\"\n",
                "",
            ),
            "registry-authentication": mutate_job(
                "      - name: Build and install local WASM packages\n",
                "      - name: Build and install local WASM packages\n"
                "        env:\n"
                "          NPM_TOKEN: forbidden\n",
            ),
            "npm-publish-authority": mutate_job(
                '          assert_inventory "$package_dir" "$expected_name" '
                '"$expected_version" "$stem"\n',
                '          assert_inventory "$package_dir" "$expected_name" '
                '"$expected_version" "$stem"\n'
                '          npm publish "$package_dir"\n',
            ),
            "release-tag-authority": mutate_job(
                "      - name: Build and install local WASM packages\n",
                "      - name: Build and install local WASM packages\n"
                "        env:\n"
                "          RELEASE_COMMAND: git tag v0.0.0\n",
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_wasm_pr_job_contract(mutated)

    def assert_wheel_priority_routes(self, job: str) -> dict[str, list[str]]:
        environment = self.yaml_block(job, "    env:")
        marker = "      WHEEL_TEST_NODES: >-\n"
        self.assertEqual(environment.count(marker), 1)
        inventory = json.loads(textwrap.dedent(environment.split(marker, 1)[1]))
        self.assertEqual(set(inventory), {"rdocx", "rpptx"})
        for family, count in (("rdocx", 42), ("rpptx", 44)):
            nodes = inventory[family]
            self.assertEqual(len(nodes), count)
            self.assertEqual(len(set(nodes)), count)
            self.assertTrue(all(node.startswith(f"crates/{family}-py/tests/") for node in nodes))
        identity = hashlib.sha256(json.dumps(inventory, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
        self.assertEqual(identity, "eee4eae3127ea9ca7ce74156c77bf837acd53a5cf915272fe77f8080a5908b05")
        expected = ('import json\nimport os\nimport subprocess\nimport sys\n\n'
                    'nodes = json.loads(os.environ["WHEEL_TEST_NODES"])[os.environ["PACKAGE_DISTRIBUTION"]]\n'
                    'subprocess.run([sys.executable, "-m", "pytest", *nodes], check=True)')
        native = self.yaml_step(job, "Install and test native wheel")
        musl = self.yaml_step(job, "Install and test musllinux wheel")
        for step in (native, musl):
            start = step.index("          import json\n")
            end = step.index("\n          PY", start)
            self.assertEqual(textwrap.dedent(step[start:end]), expected)
            self.assertEqual(step.count('subprocess.run([sys.executable, "-m", "pytest", *nodes], check=True)'), 1)
            self.assertNotIn("-k ", step)
            self.assertNotIn('"$venv_python" -m pytest', step)
        self.assertIn('PACKAGE_DISTRIBUTION="${{ matrix.package.distribution }}" "$venv_python" - <<\'PY\'', self.yaml_run_lines(native))
        self.assertIn('-e WHEEL_TEST_NODES \\', self.yaml_run_lines(musl))
        self.assertIn('"$venv_python" - << "PY"', self.yaml_run_lines(musl))
        self.assertIn("sh -euxc '", self.yaml_run_lines(musl))
        return inventory

    def test_wheel_priority_routes_preserve_exact_membership_and_both_consumers(self) -> None:
        import sys
        ci = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        job = self.yaml_block(ci, "  build-wheels:")
        inventory = self.assert_wheel_priority_routes(job)
        native = self.yaml_step(job, "Install and test native wheel")
        start = native.index("          import json\n")
        end = native.index("\n          PY", start)
        consumer = textwrap.dedent(native[start:end])
        for family in inventory:
            with patch.dict(os.environ, {"WHEEL_TEST_NODES": json.dumps(inventory), "PACKAGE_DISTRIBUTION": family}), patch("subprocess.run") as run:
                exec(compile(consumer, "wheels.yml installed priority consumer", "exec"), {})
                run.assert_called_once_with([sys.executable, "-m", "pytest", *inventory[family]], check=True)
        changed = {}
        for name, mutate in (("missing", lambda nodes: nodes.pop()),
                             ("extra", lambda nodes: nodes.append("crates/rdocx-py/tests/test_core.py::unreviewed")),
                             ("duplicate", lambda nodes: nodes.__setitem__(0, nodes[1]))):
            value = json.loads(json.dumps(inventory))
            mutate(value["rdocx"])
            old = self.yaml_block(job, "    env:")
            replacement = '    env:\n      WHEEL_TEST_NODES: >-\n' + ''.join('        ' + line + '\n' for line in json.dumps(value, indent=2).splitlines())
            changed[name] = job.replace(old, replacement, 1)
        changed["musl-env-missing"] = job.replace('            -e WHEEL_TEST_NODES \\\n', '', 1)
        changed["native-ignores-inventory"] = job.replace('PACKAGE_DISTRIBUTION="${{ matrix.package.distribution }}" "$venv_python" - <<\'PY\'', '"$venv_python" -c "pass" #', 1)
        changed["musl-env-commented"] = job.replace('            -e WHEEL_TEST_NODES', '            # -e WHEEL_TEST_NODES', 1)
        changed["musl-consumer-commented"] = job.replace('              "$venv_python" - << "PY"', '              # "$venv_python" - << "PY"', 1)
        changed["both-ignore-failure"] = job.replace('"pytest", *nodes], check=True)', '"pytest", *nodes], check=False)')
        for name, value in changed.items():
            self.assertNotEqual(job, value, name)
            with self.subTest(mutation=name), self.assertRaises((AssertionError, ValueError)):
                self.assert_wheel_priority_routes(value)

    def assert_native_font_tool_routes(self, ci: str) -> None:
        for name in ("test", "msrv"):
            job = self.yaml_block(ci, f"  {name}:")
            setup = self.yaml_step(job, "Prepare independent native font tools")
            self.assertEqual(self.yaml_direct_lines(setup, 8), ("shell: bash", "run: |"))
            self.assertEqual(self.yaml_run_lines(setup), (
                'native_venv="${RUNNER_TEMP}/native-font-tools-venv"',
                'python3 -m venv "$native_venv"',
                '"$native_venv/bin/python" -m pip install pytest==9.1.1 meson==1.9.1',
                'export PATH="$native_venv/bin:$PATH"',
                '\"$native_venv/bin/python\" -I -B crates/rdocx-py/tests/test_rendering_threads.py \\',
                '--prepare-fx195-inputs "${RUNNER_TEMP}/native-font-tools" \\',
                '--native-tools-only',
            ))
            self.assert_no_success_short_circuit(self.yaml_run_lines(setup))
            self.assertLess(job.index("Prepare independent native font tools"), job.index("Run full workspace suite"))
            self.assertIn("libcairo2-dev libglib2.0-dev", self.yaml_step(job, "Install pinned Poppler 26.01.0"))
            python = self.yaml_step(job, "Set up Python 3.12")
            self.assertIn('python-version: "3.12.9"', python)
            self.assertIn('actions/setup-python@a309ff8b426b58ec0e2a45f0f869d46889d02405', python)
        for name in ("test", "presentation-fidelity"):
            step = self.yaml_step(self.yaml_block(ci, f"  {name}:"), "Run deterministic animation golden")
            self.assertEqual(self.yaml_direct_lines(self.yaml_block(step, "        env:"), 10), ('RUST_MIN_STACK: "8388608"',))
            self.assertIn("animated_gif_and_motion_jpeg_avi_match_the_reviewed_two_machine_manifest", step)
            self.assert_no_success_short_circuit(self.operative_lines(step))

    def test_native_font_tools_and_animation_stack_routes(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_native_font_tool_routes(ci)
        job = self.yaml_block(ci, "  msrv:")
        step = self.yaml_step(job, "Prepare independent native font tools")
        animation = self.yaml_step(self.yaml_block(ci, "  test:"), "Run deterministic animation golden")
        mutations = {
            "missing": ci.replace(step, ""),
            "commented": ci.replace('--native-tools-only', '# --native-tools-only', 1),
            "swallowed": ci.replace('--native-tools-only', '--native-tools-only || true', 1),
            "wrong-version": ci.replace('meson==1.9.1', 'meson==1.9.0', 1),
            "late": ci.replace(step, "").replace(job.replace(step, ""), job.replace(step, "") + step),
            "missing-stack": ci.replace(
                animation, animation.replace('          RUST_MIN_STACK: "8388608"\n', '', 1), 1
            ),
        }
        for name, value in mutations.items():
            self.assertNotEqual(ci, value, name)
            with self.subTest(mutation=name), self.assertRaises((AssertionError, ValueError)):
                self.assert_native_font_tool_routes(value)

    def test_native_font_tool_preparation_keeps_source_and_full_mode_contract(self) -> None:
        import ast
        path = workflow.REPO / "crates/rdocx-py/tests/test_rendering_threads.py"
        source = path.read_text()
        function = next(node for node in ast.parse(source).body if isinstance(node, ast.FunctionDef) and node.name == "_fx195_prepare_inputs")
        branch = next(node for node in function.body if isinstance(node, ast.If) and ast.unparse(node.test) == "native_tools_only")
        body = ast.get_source_segment(source, branch)
        self.assertIn("assert source_guard() == before", body)
        self.assertIn("assert all(digest(p) == sha for p, sha in tool_guards.items())", body)
        self.assertIn("GITHUB_PATH", body)
        self.assertIn("'actual-independent-native-tools-prepared'", body)
        self.assertIsInstance(branch.body[-1], ast.Return)
        self.assertLess(branch.lineno, source[:source.index("    fonts = root / 'crates/oxml-layout/fonts'", source.index('def _fx195_prepare_inputs'))].count('\n') + 1)
        self.assertIn("2357ed966c6ced7bfa720b0640c0231065af01158fbea215093ffa15aed44371", source)
        self.assertIn("assert identities[name] == name + ' (HarfBuzz) 14.4.0'", source)
        self.assertIn("'actual-independent-inputs-prepared'", source)
        self.assertIn("'actual_transitive_abi_qualified': True", source)
        self.assertIn("'rustc_verbose_version': compiler_version", source)

    def test_closed_main_sprint_tag_guard_executes_actual_shell(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        step = self.yaml_step(self.yaml_block(wheels, "  release-assets:"), "Verify tag points to the closed main merge")
        shell = '\n'.join(self.yaml_run_lines(step))
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            remote = root / "remote.git"
            subprocess.run(["git", "init", "--bare", str(remote)], check=True, capture_output=True)
            repo = root / "repo"
            subprocess.run(["git", "clone", str(remote), str(repo)], check=True, capture_output=True)
            def git(*args):
                return subprocess.check_output(["git", "-C", str(repo), *args], stderr=subprocess.DEVNULL).decode().strip()
            git("config", "user.name", "Guard test")
            git("config", "user.email", "guard@example.invalid")
            git("checkout", "-b", "main")
            git("commit", "--allow-empty", "-m", "first")
            head = git("rev-parse", "HEAD")
            git("push", "origin", "main")
            cases = (("s91", True, True), ("s91.1", True, True), ("", True, False),
                     ("S91.1", True, False), ("s91.1x", True, False),
                     ("s91.1.2", True, False), ("s91", False, False),
                     ("duplicate", True, False), ("wrong-main", True, False))
            for name, annotated, expected in cases:
                for tag in git("tag").splitlines():
                    git("tag", "-d", tag)
                tags = ("s91", "s91.1") if name == "duplicate" else ("s91.1",) if name == "wrong-main" else (name,) if name else ()
                for tag in tags:
                    git("tag", "-a", tag, "-m", "closed") if annotated else git("tag", tag)
                sha = head
                if name == "wrong-main":
                    git("commit", "--allow-empty", "-m", "not main")
                    sha = git("rev-parse", "HEAD")
                result = subprocess.run(["bash", "-e", "-o", "pipefail", "-c", shell], cwd=repo,
                                        env={**os.environ, "GITHUB_SHA": sha}, capture_output=True)
                with self.subTest(case=name, annotated=annotated):
                    self.assertEqual(result.returncode == 0, expected, result.stderr.decode())

    def assert_wheels_workflow_contract(self, workflow_bytes: bytes) -> None:
        wheels = workflow_bytes.decode("utf-8", errors="strict")
        self.assertIn('tags: ["v*", "rpptx-v*"]', wheels)
        self.assertNotIn('tags: ["py-rdocx-v*", "py-rpptx-v*"]', wheels)
        self.assertIn("workflow_dispatch:", wheels)
        self.assertEqual(wheels.count("  build-wheels:\n"), 1)
        self.assertEqual(wheels.count("  build-sdists:\n"), 1)
        self.assertEqual(wheels.count("  build-wasm-npm:\n"), 1)
        self.assertEqual(wheels.count("  build-cli-assets:\n"), 1)
        self.assertEqual(wheels.count("  release-assets:\n"), 1)
        self.assertEqual(wheels.count("  publish-crates:\n"), 1)
        self.assertEqual(wheels.count("  publish-pypi:\n"), 1)
        self.assertEqual(wheels.count("  publish-npm:\n"), 1)
        self.assertEqual(wheels.count("  release:\n"), 1)
        self.assertNotIn("continue-on-error:", wheels)
        self.assertNotIn("|| true", wheels)
        self.assertNotIn("git tag -a", wheels)
        self.assertNotIn("git tag -f", wheels)
        self.assertNotIn("git push", wheels)
        actions = re.findall(r"^\s*(?:-\s*)?uses:\s*([^\s#]+)", wheels, re.MULTILINE)
        self.assertTrue(actions)
        self.assertTrue(all(re.search(r"@[0-9a-f]{40}$", action) for action in actions))

        wheel_build = self.yaml_block(wheels, "  build-wheels:")
        sdist_build = self.yaml_block(wheels, "  build-sdists:")
        npm_build = self.yaml_block(wheels, "  build-wasm-npm:")
        cli_build = self.yaml_block(wheels, "  build-cli-assets:")
        cli_review = self.yaml_block(wheels, "  cli-assets:")
        aggregate = self.yaml_block(wheels, "  release-assets:")
        crates = self.yaml_block(wheels, "  publish-crates:")
        pypi = self.yaml_block(wheels, "  publish-pypi:")
        npm_pub = self.yaml_block(wheels, "  publish-npm:")
        release = self.yaml_block(wheels, "  release:")
        for build in (wheel_build, sdist_build, npm_build, cli_build):
            self.assertIn("id-token: write", build)
            self.assertIn("attestations: write", build)
            self.assertIn("actions/attest-build-provenance@4d101475d8b20a2381f78447822ac1eab6504dd8", build)
            self.assertIn("subject-path: dist/*", build)
            self.assertLess(build.index("Attest built artifact"), build.index("Upload "))
        self.assertEqual(wheels.count("Attest built artifact"), 4)
        for distribution, crate in (("rdocx", "rdocx-py"), ("rpptx", "rpptx-py")):
            self.assertIn(f"distribution: {distribution}, crate: {crate}", wheel_build)
            self.assertIn(f"distribution: {distribution}, crate: {crate}", sdist_build)
        for distribution, crate, stem in (("rdocx", "rdocx-wasm", "rdocx_wasm"), ("rpptx", "rpptx-wasm", "rpptx_wasm")):
            self.assertIn(f"distribution: {distribution}, crate: {crate}, stem: {stem}", npm_build)
        for target in (
            "x86_64-unknown-linux-gnu", "aarch64-unknown-linux-gnu",
            "x86_64-unknown-linux-musl", "x86_64-apple-darwin",
            "aarch64-apple-darwin", "x86_64-pc-windows-msvc",
        ):
            self.assertIn(f"target: {target}", wheel_build)
            self.assertIn(f"target: {target}", cli_build)
            self.assertIn(f'"{target}"', aggregate)
        for release_tag, distribution in (("refs/tags/v", "rdocx"), ("refs/tags/rpptx-v", "rpptx")):
            self.assertIn(release_tag, wheel_build)
            self.assertIn(release_tag, sdist_build)
            self.assertIn(f"distribution=\"{distribution}\"", aggregate.replace("distribution=", "distribution=\"").replace("; binary", "\"; binary")) if False else None
        self.assertIn("cp39-abi3", wheel_build)
        self.assertIn("Install and test native wheel", wheel_build)
        self.assertIn("Install and test musllinux wheel", wheel_build)
        self.assertIn("Validate installed typing surface", wheel_build)
        self.assert_wheel_priority_routes(wheel_build)
        signing = self.yaml_step(cli_build, "Qualify selected CLI signing")
        self.assertIn('SIGNING_FAMILY: ${{ steps.selected.outputs.binary }}', signing)
        self.assertIn('export SIGNING_BINARY="target/${{ matrix.platform.target }}/release/${{ steps.selected.outputs.binary }}"', signing)
        self.assertIn("          python - <<'PY'\n          import ast", signing)
        start = signing.index("          import ast\n")
        end = signing.index("\n          PY", start)
        program = textwrap.dedent(signing[start:end]) + "\n"
        compile(program, "wheels selected CLI signing acceptance", "exec")
        self.assertEqual(hashlib.sha256(program.encode()).hexdigest(), "e76a27d86837251ecb01de6b93e5a1c9433791f2de2e2ebe0635e19d01e0e53a")
        python = cli_build[cli_build.index("      - uses: actions/setup-python@"):cli_build.index("      - name: Select Rust release family")]
        self.assertNotIn("if:", python)
        self.assertIn("needs: build-cli-assets", cli_review)
        self.assertIn("expected_members = {executable, \"README.md\", \"LICENSE\"}", cli_review)
        pax = self.yaml_step(sdist_build, "Write the source distribution in POSIX pax format")
        self.assertIn("format=tarfile.PAX_FORMAT", pax)
        self.assertLess(sdist_build.index(pax), sdist_build.index("Attest built artifact"))
        self.assertIn("needs: [cli-assets, build-wheels, build-sdists, build-wasm-npm, semver-evidence]", aggregate)
        self.assertIn("git fetch --tags origin main:refs/remotes/origin/main", aggregate)
        self.assertIn('[[ "${GITHUB_SHA}" == "${main_sha}" ]]', aggregate)
        self.assertIn('git tag --points-at "${GITHUB_SHA}" --list \'s[0-9]*\'', aggregate)
        self.assertIn('git cat-file -t "refs/tags/${sprint_tags}"', aggregate)
        self.assertIn('[[ "${sprint_tags}" =~ ^s[0-9]+(\\.[0-9]+)?$ ]]', aggregate)
        self.assertIn("sed '/^$/d' | wc -l | tr -d ' '", aggregate)
        self.assertIn('\" == 1 ]]', aggregate)
        self.assertIn('[[ "$(git cat-file -t "refs/tags/${sprint_tags}")" == tag ]]', aggregate)
        self.assertLess(aggregate.index("Verify tag points to the closed main merge"), aggregate.index("Verify publication archives"))
        self.assertIn('unified-release-family "${{ github.ref_name }}"', aggregate)
        self.assertIn("Verify selected package inventory", aggregate)
        self.assertIn("validate_release_package_inventory(", aggregate)
        self.assertIn('Path("target/package")', aggregate)
        self.assertIn('python-release-artifacts "${GITHUB_REF_NAME}" python-dist', aggregate)
        self.assertIn('npm-release-artifacts "${GITHUB_REF_NAME}" npm-dist', aggregate)
        self.assertIn("assert {path.name for path in cli.iterdir()} == expected_cli", aggregate)
        self.assertIn("assert len(list(python.iterdir())) == 7", aggregate)
        self.assertIn("assert len(list(npm.iterdir())) == 1", aggregate)
        self.assertIn("assert len(subjects) == 14", aggregate)
        self.assertIn("SHA256SUMS", aggregate)
        self.assertIn("sha256sum --check SHA256SUMS", aggregate)
        self.assertIn('gh attestation verify "$asset" -R tensorbee/rdocx', aggregate)
        self.assertIn("--signer-workflow tensorbee/rdocx/.github/workflows/wheels.yml", aggregate)
        self.assertIn('--source-digest "${GITHUB_SHA}"', aggregate)
        self.assertIn("family-release-assets-${{ github.ref_name }}", aggregate)
        self.assertIn("needs: release-assets", crates)
        self.assertIn("needs: release-assets", pypi)
        self.assertIn("needs: release-assets", npm_pub)
        self.assertIn("CARGO_REGISTRY_TOKEN:", crates)
        self.assertEqual(wheels.count("CARGO_REGISTRY_TOKEN:"), 1)
        self.assertIn('unified-release-family "${{ github.ref_name }}"', crates)
        self.assertIn("environment: pypi", pypi)
        self.assertIn("id-token: write", pypi)
        self.assertIn("pypa/gh-action-pypi-publish@cef221092ed1bacb1cc03d23a2d87d1d172e277b", pypi)
        self.assertIn("pattern: artifact-wheel-${{ steps.selected.outputs.distribution }}*", pypi)
        self.assertIn("name: artifact-sdist-${{ steps.selected.outputs.distribution }}", pypi)
        self.assertNotIn("pattern: artifact-*-", pypi)
        self.assertIn('python-release-artifacts "${GITHUB_REF_NAME}" dist', pypi)
        self.assertIn("pattern: artifact-wheel-${{ steps.selected.outputs.distribution }}*", aggregate)
        self.assertIn("name: artifact-sdist-${{ steps.selected.outputs.distribution }}", aggregate)
        self.assertIn("name: artifact-npm-${{ steps.selected.outputs.distribution }}", aggregate)
        self.assertNotIn("pattern: artifact-*-", aggregate)
        self.assertIn("cargo install wasm-pack --version 0.15.0 --locked", npm_build)
        self.assertIn("7c3bc16599c8274a04d34a504fe4be2047884f900e0e2da2f6fb9cd667183be4", npm_build)
        self.assertIn('stage-npm-package "${{ matrix.package.distribution }}" "$pkg_dir"', npm_build)
        self.assertIn('npm-release-artifacts "$selected_tag" dist', npm_build)
        self.assertIn("environment: npm", npm_pub)
        self.assertIn("id-token: write", npm_pub)
        self.assertNotIn("NODE_AUTH_TOKEN", npm_pub)
        self.assertNotIn("NPM_TOKEN", npm_pub)
        self.assertIn('npm-release-artifacts "${GITHUB_REF_NAME}" dist', npm_pub)
        self.assertIn('npm publish "$PWD/dist/$tarball" --dry-run --offline --ignore-scripts --access public', npm_build)
        self.assertIn('npm publish "$PWD"/dist/*.tgz --provenance --access public', npm_pub)
        self.assertIn("needs: [publish-crates, publish-pypi, publish-npm, release-assets]", release)
        self.assertIn("contents: write", release)
        self.assertIn('published-unified-release "${{ github.ref_name }}"', release)
        self.assertLess(release.index("Verify selected registry publication"), release.index("Create GitHub Release from reviewed notes"))
        self.assertIn('gh release create "${{ github.ref_name }}"', release)
        self.assertIn('"${RUNNER_TEMP}/family-assets/"*', release)
        for job in (cli_build, cli_review):
            self.assertEqual(
                [line.strip() for line in job.splitlines() if line.startswith("    if:")],
                ["if: github.event_name == 'workflow_dispatch' || github.event_name == 'push'"],
            )
        for job in (aggregate, crates, release):
            self.assertEqual(
                [line.strip() for line in job.splitlines() if line.startswith("    if:")],
                ["if: github.event_name == 'push'"],
            )
        for job in (pypi, npm_pub):
            self.assertEqual(
                [line.strip() for line in job.splitlines() if line.startswith("    if:")],
                ["if: github.event_name == 'push' && (startsWith(github.ref, 'refs/tags/v') || startsWith(github.ref, 'refs/tags/rpptx-v'))"],
            )

    def test_fx240_cli_signing_route_rejects_skipped_or_weakened_acceptance(self) -> None:
        source = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        self.assert_wheels_workflow_contract(source.encode())
        changes = {
            "missing-execution": source.replace("          python - <<'PY'\n          import ast", "          true # skipped\n          import ast", 1),
            "wrong-family": source.replace('SIGNING_FAMILY: ${{ steps.selected.outputs.binary }}', 'SIGNING_FAMILY: rdocx', 1),
            "partial-success": source.replace('assert checked["status"] == "partial"', 'assert checked["status"] == "valid"', 1),
            "unsigned-success": source.replace('assert run(["verify-signatures", original, "--json"], 1)', 'assert run(["verify-signatures", original, "--json"], 0)', 1),
        }
        for label, changed in changes.items():
            self.assertNotEqual(source, changed, label)
            with self.subTest(case=label), self.assertRaises((AssertionError, ValueError)):
                self.assert_wheels_workflow_contract(changed.encode())

    def test_wheels_npm_smoke_installs_the_local_tarball(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        npm_build = self.yaml_block(wheels, "  build-wasm-npm:")
        smoke = self.yaml_step(npm_build, "Build, stage, validate, and smoke-test npm tarball")
        install = next(line for line in self.yaml_run_lines(smoke) if line.startswith("npm install "))
        self.assertTrue(install.endswith('"$PWD/dist/$tarball"'), install)

    def test_wheels_workflow_covers_every_package_target_and_clean_install(
        self,
    ) -> None:
        workflow_bytes = (
            workflow.REPO / ".github/workflows/wheels.yml"
        ).read_bytes()
        self.assert_wheels_workflow_contract(workflow_bytes)

    def test_wheels_workflow_rejects_matrix_and_security_mutations(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        self.assert_wheels_workflow_contract(wheels.encode())
        mutations = {
            "missing-main-sha-check": ('[[ "${GITHUB_SHA}" == "${main_sha}" ]]', 'true'),
            "missing-sprint-tag-check": ('git tag --points-at "${GITHUB_SHA}" --list \'s[0-9]*\'', 'echo s86'),
            "sprint-tag-not-annotated": ('git cat-file -t "refs/tags/${sprint_tags}"', 'echo tag'),
            "missing-sprint-count": ('| wc -l | tr -d \' \'', '| echo 1 #'),
            "missing-annotation-comparison": ('\" == tag ]]', '\" == commit ]]'),
            "missing-package-inventory": (
                'validate_release_package_inventory(', 'print('
            ),
            "legacy-tag": ('tags: ["v*", "rpptx-v*"]', 'tags: ["py-rdocx-v*"]'),
            "missing-wheel-target": ("target: x86_64-pc-windows-msvc", "target: missing-target"),
            "missing-sdist": ('  build-sdists:\n', '  missing-sdists:\n'),
            "missing-cli": ('  build-cli-assets:\n', '  missing-cli:\n'),
            "missing-aggregate": ('  release-assets:\n', '  missing-assets:\n'),
            "missing-attestation": ('subject-path: dist/*', 'subject-path: missing/*'),
            "missing-verification": ('gh attestation verify "$asset"', 'echo "$asset"'),
            "wrong-signer": ('--signer-workflow tensorbee/rdocx/.github/workflows/wheels.yml', '--signer-workflow other/repo/workflow.yml'),
            "missing-checksums": ('sha256sum --check SHA256SUMS', 'echo SHA256SUMS'),
            "missing-fourteen": ('assert len(subjects) == 14', 'assert len(subjects) > 0'),
            "early-crates": ('needs: release-assets', 'needs: build-cli-assets'),
            "early-release": ('needs: [publish-crates, publish-pypi, publish-npm, release-assets]', 'needs: release-assets'),
            "missing-registry-verification": ('published-unified-release "${{ github.ref_name }}"', 'echo ok'),
            "manual-publication": ("if: github.event_name == 'push' && (startsWith(github.ref, 'refs/tags/v')", "if: github.event_name == 'workflow_dispatch' && (startsWith(github.ref, 'refs/tags/v')"),
            "wrong-pypi-environment": ('environment: pypi', 'environment: test'),
            "wrong-npm-environment": ('environment: npm', 'environment: test'),
            "ambiguous-npm-publish-path": (
                'npm publish "$PWD"/dist/*.tgz', 'npm publish dist/*.tgz',
            ),
            "missing-npm-publish-dry-run": (
                'npm publish "$PWD/dist/$tarball" --dry-run', 'npm pack "$PWD/dist/$tarball" --dry-run',
            ),
            "non-pax-sdist": ('format=tarfile.PAX_FORMAT', 'format=tarfile.GNU_FORMAT'),
            "wildcard-pypi-download": (
                "pattern: artifact-wheel-${{ steps.selected.outputs.distribution }}*",
                "pattern: artifact-*-${{ steps.selected.outputs.distribution }}*",
            ),
            "npm-long-lived-token": (
                "    environment: npm\n",
                "    environment: npm\n    env:\n      NPM_TOKEN: forbidden\n",
            ),
            "unlocked-wasm-pack-in-wheels": (
                "cargo install wasm-pack --version 0.15.0 --locked",
                "cargo install wasm-pack --version 0.15.0",
            ),
            "wrong-wasm-opt-sha-in-wheels": (
                "7c3bc16599c8274a04d34a504fe4be2047884f900e0e2da2f6fb9cd667183be4",
                "0000000000000000000000000000000000000000000000000000000000000000",
            ),
            "missing-stage-npm-in-wheels": (
                'stage-npm-package "${{ matrix.package.distribution }}" "$pkg_dir"',
                "echo skipped",
            ),
            "unpinned-action": ('actions/attest-build-provenance@4d101475d8b20a2381f78447822ac1eab6504dd8', 'actions/attest-build-provenance@v4'),
            "fallback": ('cargo publish -p rdocx-opc', 'cargo publish -p rdocx-opc || true'),
        }
        for header in ("build-cli-assets", "cli-assets", "release-assets", "publish-crates", "publish-pypi", "publish-npm", "release"):
            original_job = self.yaml_block(wheels, f"  {header}:")
            condition = next(line for line in original_job.splitlines(keepends=True) if line.startswith("    if:"))
            for replacement in ("    if: github.event_name == 'workflow_dispatch'\n",
                                "    if: github.event_name == 'push' || github.event_name == 'workflow_dispatch'\n"):
                with self.subTest(job=header, condition=replacement):
                    changed_job = original_job.replace(condition, replacement, 1)
                    with self.assertRaises(AssertionError):
                        self.assert_wheels_workflow_contract(wheels.replace(original_job, changed_job, 1).encode())
        for name, (before, after) in mutations.items():
            with self.subTest(name=name):
                self.assertIn(before, wheels)
                mutated = wheels.replace(before, after, 1)
                self.assertNotEqual(mutated, wheels)
                with self.assertRaises(AssertionError):
                    self.assert_wheels_workflow_contract(mutated.encode())

    def assert_publish_preflight_contract(self, publish: str) -> None:
        publishable_crates = (
            "oxml-core",
            "oxml-drawing",
            "oxml-layout",
            "oxml-media",
            "oxml-opc",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rdocx",
            "rdocx-cli",
            "rdocx-html",
            "rdocx-layout",
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-pdf",
            "rpptx",
            "rpptx-cli",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-oxml",
            "rpptx-render",
        )
        marker = "      - name: Verify publication archives\n"
        self.assertEqual(publish.count(marker), 1)
        start = publish.index(marker)
        end = publish.index("\n      - name:", start + len(marker))
        block = publish[start:end]

        self.assertEqual(block.count("cargo publish --workspace --dry-run"), 1)
        for package in publishable_crates:
            config = (
                f"--config 'patch.crates-io.{package}.path=\"crates/{package}\"'"
            )
            self.assertEqual(block.count(config), 1, package)
        self.assertEqual(block.count("--config 'patch.crates-io."), 22)
        self.assertNotIn("--no-verify", block)
        self.assertNotIn("continue-on-error", block)

    def assert_publish_workflow_contract(self, publish: str) -> None:
        stable_crates = (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        )
        incubating_crates = (
            "oxml-core",
            "oxml-opc",
            "oxml-media",
            "oxml-layout",
            "oxml-drawing",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-render",
            "rpptx",
            "rpptx-cli",
        )

        self.assertIn('tags: ["v*", "rpptx-v*"]', publish)
        for step_name, condition, packages in (
            (
                "Publish stable allowlist",
                "if: startsWith(github.ref_name, 'v')",
                stable_crates,
            ),
            (
                "Publish incubating allowlist",
                "if: startsWith(github.ref_name, 'rpptx-v')",
                incubating_crates,
            ),
        ):
            marker = f"      - name: {step_name}\n"
            self.assertEqual(publish.count(marker), 1)
            start = publish.index(marker)
            block_lines = []
            for line in publish[start:].splitlines():
                if block_lines and (
                    line.startswith("      - ")
                    or (line.strip() and len(line) - len(line.lstrip()) <= 4)
                ):
                    break
                block_lines.append(line)
            block = "\n".join(block_lines)

            conditions = [line.strip() for line in block_lines if "if:" in line]
            self.assertEqual(conditions, [condition])
            self.assertNotIn("continue-on-error", block)
            run_index = next(
                index
                for index, line in enumerate(block_lines)
                if line.strip() == "run: |"
            )
            commands = [
                line.strip()
                for line in block_lines[run_index + 1 :]
                if line.strip()
            ]
            expected_commands = []
            for index, package in enumerate(packages):
                expected_commands.append(f"cargo publish -p {package}")
                if index + 1 < len(packages):
                    expected_commands.append("sleep 60")
            self.assertEqual(commands, expected_commands)

            package_position = {name: index for index, name in enumerate(packages)}
            for name in packages:
                manifest = tomllib.loads(
                    (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                        encoding="utf-8"
                    )
                )
                for dependency in manifest.get("dependencies", {}):
                    if dependency in package_position:
                        self.assertLess(
                            package_position[dependency],
                            package_position[name],
                            f"{dependency} must publish before {name}",
                        )

        actual_publish_commands = [
            line.strip()
            for line in publish.splitlines()
            if line.strip().startswith("cargo publish -p ")
        ]
        expected_publish_commands = [
            f"cargo publish -p {package}"
            for package in stable_crates + incubating_crates
        ]
        self.assertEqual(actual_publish_commands, expected_publish_commands)

    def assert_rust_release_assets_contract(self, publish: str) -> None:
        build = self.yaml_block(publish, "  build-cli-assets:")
        publish_job = self.yaml_block(publish, "  publish-crates:")
        aggregate = self.yaml_block(publish, "  cli-assets:")
        release = self.yaml_block(publish, "  release:")

        expected_platforms = (
            ("linux-x86_64", "ubuntu-24.04", "x86_64-unknown-linux-gnu", "tar.gz"),
            ("linux-aarch64", "ubuntu-24.04-arm", "aarch64-unknown-linux-gnu", "tar.gz"),
            ("linux-musl-x86_64", "ubuntu-24.04", "x86_64-unknown-linux-musl", "tar.gz"),
            ("macos-x86_64", "macos-15-intel", "x86_64-apple-darwin", "tar.gz"),
            ("macos-arm64", "macos-26", "aarch64-apple-darwin", "tar.gz"),
            ("windows-x86_64", "windows-2025", "x86_64-pc-windows-msvc", "zip"),
        )
        rows = tuple(
            re.findall(
                r"- \{ label: ([^,]+), runner: ([^,]+), target: ([^,]+), archive: ([^ }]+) \}",
                build,
            )
        )
        self.assertEqual(rows, expected_platforms)
        self.assertIn("fail-fast: false", build)
        self.assertIn("runs-on: ${{ matrix.platform.runner }}", build)
        self.assertIn("targets: ${{ matrix.platform.target }}", build)
        self.assertIn("v*) package=rdocx-cli; binary=rdocx; version=${GITHUB_REF_NAME#v} ;;", build)
        self.assertIn("rpptx-v*) package=rpptx-cli; binary=rpptx; version=${GITHUB_REF_NAME#rpptx-v} ;;", build)
        self.assertIn("cargo build --release --locked", build)
        self.assertIn('--package "${{ steps.selected.outputs.package }}"', build)
        self.assertIn('--target "${{ matrix.platform.target }}"', build)
        self.assertIn('"$binary_path" --version', build)
        self.assertIn('"$binary_path" --help', build)
        self.assertIn('"$binary_path" inspect --help', build)
        self.assertIn('cp "crates/${{ steps.selected.outputs.package }}/README.md" "$stage/README.md"', build)
        self.assertIn('cp LICENSE "$stage/LICENSE"', build)
        self.assertIn('tar -C "$stage" -czf "$archive_path" "$binary" README.md LICENSE', build)
        self.assertIn('7z a -tzip "$archive_path" "${binary}.exe" README.md LICENSE', build)
        self.assertIn("sudo apt-get install --yes musl-tools", build)
        self.assertIn('build_args+=(--no-default-features)', build)
        self.assertIn("if-no-files-found: error", build)
        self.assertNotIn("continue-on-error", build)
        self.assert_no_success_short_circuit(self.operative_lines(build))
        self.assertEqual(publish.count("CARGO_REGISTRY_TOKEN:"), 1)
        self.assertIn("CARGO_REGISTRY_TOKEN:", publish_job)
        self.assertNotIn("CARGO_REGISTRY_TOKEN:", build + aggregate + release)
        self.assertIn("needs: release-assets", publish_job)

        actions = tuple(
            match.group(1)
            for match in re.finditer(
                r"^\s*(?:-\s*)?uses:\s*([^\s#]+)", publish, re.MULTILINE
            )
        )
        self.assertTrue(actions)
        self.assertTrue(
            all(re.search(r"@[0-9a-f]{40}$", action) for action in actions),
            actions,
        )

        self.assertIn("needs: build-cli-assets", aggregate)
        self.assertIn("pattern: cli-asset-*", aggregate)
        self.assertIn("merge-multiple: true", aggregate)
        self.assertIn("expected_targets = {", aggregate)
        self.assertIn('"x86_64-pc-windows-msvc": ".zip"', aggregate)
        self.assertIn('"aarch64-unknown-linux-gnu": ".tar.gz"', aggregate)
        self.assertIn('expected_members = {executable, "README.md", "LICENSE"}', aggregate)
        self.assertIn("def normalize_text(payload: bytes) -> bytes:", aggregate)
        self.assertIn('return payload.replace(b"\\r\\n", b"\\n")', aggregate)
        self.assertIn(
            'normalize_text(payloads["README.md"]) == normalize_text(expected_readme)',
            aggregate,
        )
        self.assertIn(
            'normalize_text(payloads["LICENSE"]) == normalize_text(expected_license)',
            aggregate,
        )
        self.assertIn("if-no-files-found: error", aggregate)
        self.assertNotIn("continue-on-error", aggregate)
        validate = self.yaml_step(aggregate, "Validate CLI archives")
        self.assert_no_success_short_circuit(self.yaml_run_lines(validate))

        family = self.yaml_block(publish, "  release-assets:")
        self.assertIn("needs: [cli-assets, build-wheels, build-sdists, build-wasm-npm, semver-evidence]", family)
        self.assertIn('assert len(subjects) == 14', family)
        self.assertIn('assert len(list(python.iterdir())) == 7', family)
        self.assertIn('assert len(list(npm.iterdir())) == 1', family)
        self.assertIn('SHA256SUMS', family)
        self.assertIn('sha256sum --check SHA256SUMS', family)
        self.assertIn('gh attestation verify "$asset" -R tensorbee/rdocx', family)
        self.assertIn("family-release-assets-${{ github.ref_name }}", family)

        self.assertIn("needs: [publish-crates, publish-pypi, publish-npm, release-assets]", release)
        download = self.yaml_step(release, "Download reviewed CLI assets")
        create = self.yaml_step(release, "Create GitHub Release from reviewed notes")
        self.assertIn("family-release-assets-${{ github.ref_name }}", download)
        self.assertIn('"${RUNNER_TEMP}/family-assets/"*', create)
        self.assertLess(release.index(download), release.index(create))

        for crate, tag, binary in (
            ("rdocx-cli", "v{ version }", "rdocx"),
            ("rpptx-cli", "rpptx-v{ version }", "rpptx"),
        ):
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{crate}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            metadata = manifest["package"]["metadata"]["binstall"]
            self.assertEqual(
                metadata["pkg-url"],
                f"{{ repo }}/releases/download/{tag}/{binary}-{{ target }}.tar.gz",
            )
            self.assertEqual(metadata["bin-dir"], f"{binary}{{ binary-ext }}")
            self.assertEqual(metadata["pkg-fmt"], "tgz")
            self.assertEqual(
                metadata["disabled-strategies"], ["quick-install", "compile"]
            )
            windows = metadata["overrides"]["x86_64-pc-windows-msvc"]
            self.assertEqual(
                windows["pkg-url"],
                f"{{ repo }}/releases/download/{tag}/{binary}-{{ target }}.zip",
            )
            self.assertEqual(windows["pkg-fmt"], "zip")
            self.assertEqual(manifest["features"]["default"], ["system-fonts"])
            self.assertEqual(
                manifest["features"]["system-fonts"],
                [f"{binary}/system-fonts"],
            )

    def assert_release_notes_publish_contract(self, publish: str) -> None:
        publish_job = self.yaml_block(publish, "  publish-crates:")
        prepublish = self.yaml_step(publish_job, "Verify reviewed release notes")
        validation_command = (
            "run: python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --check'
        )
        self.assertEqual(
            self.yaml_direct_lines(prepublish, 8),
            (validation_command,),
        )
        self.assert_no_success_short_circuit(self.operative_lines(prepublish))
        for publish_command in (
            "cargo publish -p rdocx-opc",
            "cargo publish -p oxml-core",
        ):
            self.assertLess(
                publish_job.index(prepublish),
                publish_job.index(publish_command),
                publish_command,
            )

        release = self.yaml_block(publish, "  release:")
        steps = self.yaml_steps(release)
        self.assertEqual(
            tuple(
                self.yaml_step_identity(step, index)
                for index, step in enumerate(steps, 1)
            ),
            (
                "step:1",
                "Download reviewed CLI assets",
                "Verify selected registry publication",
                "Create GitHub Release from reviewed notes",
            ),
        )
        create = self.yaml_step(release, "Create GitHub Release from reviewed notes")
        self.assertEqual(
            self.yaml_direct_lines(create, 8),
            ("run: |", "env:"),
        )
        self.assertIn(
            "GH_TOKEN: ${{ secrets.GITHUB_TOKEN }}",
            self.yaml_direct_lines(create, 10),
        )
        commands = (
            "python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --check',
            "python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --render > '
            '"$RUNNER_TEMP/release-notes.md"',
            "python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --render | cmp - '
            '"$RUNNER_TEMP/release-notes.md"',
            'gh release create "${{ github.ref_name }}" '
            '"${RUNNER_TEMP}/family-assets/"* --notes-file '
            '"$RUNNER_TEMP/release-notes.md"',
        )
        self.assertEqual(self.yaml_run_lines(create), commands)
        self.assertEqual(create.count("python3 scripts/sprint_workflow.py"), 3)
        self.assertEqual(create.count('"${{ github.ref_name }}" --check'), 1)
        self.assertEqual(create.count("--render"), 2)
        self.assertEqual(create.count("cmp -"), 1)
        self.assertEqual(create.count("--notes-file"), 1)
        self.assertNotIn("--generate-notes", publish)
        self.assert_no_success_short_circuit(self.operative_lines(create))

    def test_preset_geometry_provenance_is_recorded(self) -> None:
        rendering = (workflow.REPO / "docs/hld/08-rendering-spec.md").read_text(
            encoding="utf-8"
        )
        risks = (
            workflow.REPO / "docs/hld/13-risks-and-open-questions.md"
        ).read_text(encoding="utf-8")
        decision = rendering + risks

        self.assertIn("ECMA-376-1_5th_edition_december_2016.zip", decision)
        self.assertIn(
            "OfficeOpenXML-DrawingMLGeometries.zip/presetShapeDefinitions.xml",
            decision,
        )
        self.assertIn("187 preset shape definitions", decision)
        self.assertIn(
            "2f7c868d857c1e3c4b5a6068759fe0e07d77ad58377a6618d1b02ba3507b6939",
            decision,
        )
        self.assertIn("Ecma software policy", decision)
        self.assertIn("three-clause BSD", decision)
        self.assertIn("retain the Ecma copyright notice", decision)

    def test_libreoffice_preset_table_remains_rejected(self) -> None:
        rendering = (workflow.REPO / "docs/hld/08-rendering-spec.md").read_text(
            encoding="utf-8"
        )
        risks = (
            workflow.REPO / "docs/hld/13-risks-and-open-questions.md"
        ).read_text(encoding="utf-8")
        decision = rendering + risks

        self.assertIn("LibreOffice's preset table must not be used", decision)
        self.assertIn("MPL-2.0 file-level copyleft", decision)

    def test_validation_only_sprint_initialises_without_wave_rows(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            current = root / "CURRENT_SPRINT.md"
            scratch = root / "scratch"
            current.write_text(
                "# Current Sprint, S11\n\n"
                "**Validation-only**: yes\n\n"
                "## The wave\n\n"
                "| F-ID | Title | Size | Status | Owner |\n"
                "|---|---|---|---|---|\n",
                encoding="utf-8",
            )
            args = argparse.Namespace(
                sprint="S11",
                resume=False,
                force=False,
                max_review_passes=3,
                max_workers=None,
            )

            with (
                patch.object(workflow, "CURRENT_SPRINT", current),
                patch.object(workflow, "SCRATCH", scratch),
            ):
                workflow.cmd_init(args)

            saved = json.loads((scratch / "S11-run.json").read_text(encoding="utf-8"))
            self.assertEqual(saved["features"], {})
            self.assertEqual(saved["phase"], "design")

    def test_init_resume_refreshes_feature_metadata_without_losing_progress(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            current = root / "CURRENT_SPRINT.md"
            scratch = root / "scratch"
            current.write_text(
                "# Current Sprint, S11\n\n"
                "| F-ID | Title | Size | Status | Owner |\n"
                "|---|---|---|---|---|\n"
                "| F-001 | Refreshed title | M | in-progress | claude |\n"
                "| F-002 | Newly added | S | pending | - |\n",
                encoding="utf-8",
            )
            existing = {
                "schema_version": workflow.SCHEMA_VERSION,
                "sprint": "S11",
                "phase": "implementation",
                "max_review_passes": 3,
                "max_workers": 2,
                "features": {
                    "F-001": {
                        "state": "reviewed",
                        "size": "S",
                        "title": "Original title",
                        "owner": "codex",
                        "wave": 2,
                        "branch": "work/f-001-codex",
                        "worktree": "/private/tmp/f-001",
                        "head": "abc123",
                        "handoff": "consumed",
                        "integration_commit": "def456",
                    }
                },
                "reviews": [{"pass": 1, "blocking": 0, "head": "def456"}],
                "verifications": [
                    {"scope": "full", "passed": True, "head": "def456"}
                ],
            }
            scratch.mkdir()
            (scratch / "S11-run.json").write_text(
                json.dumps(existing), encoding="utf-8"
            )
            args = argparse.Namespace(
                sprint="S11",
                resume=True,
                force=False,
                max_review_passes=4,
                max_workers=3,
            )

            with (
                patch.object(workflow, "CURRENT_SPRINT", current),
                patch.object(workflow, "SCRATCH", scratch),
            ):
                workflow.cmd_init(args)

            saved = json.loads((scratch / "S11-run.json").read_text(encoding="utf-8"))
            refreshed = saved["features"]["F-001"]
            self.assertEqual(refreshed["title"], "Refreshed title")
            self.assertEqual(refreshed["size"], "M")
            for field in (
                "state",
                "owner",
                "wave",
                "branch",
                "worktree",
                "head",
                "handoff",
                "integration_commit",
            ):
                self.assertEqual(refreshed[field], existing["features"]["F-001"][field])
            self.assertEqual(saved["reviews"], existing["reviews"])
            self.assertEqual(saved["verifications"], existing["verifications"])
            self.assertEqual(saved["phase"], "implementation")
            self.assertEqual(saved["max_review_passes"], 4)
            self.assertEqual(saved["max_workers"], 3)
            self.assertEqual(
                saved["features"]["F-002"],
                {
                    "state": "pending",
                    "size": "S",
                    "title": "Newly added",
                    "owner": None,
                },
            )

    def test_empty_sprint_without_validation_marker_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            current = Path(directory) / "CURRENT_SPRINT.md"
            current.write_text(
                "# Current Sprint, S11\n\n"
                "| F-ID | Title | Size | Status | Owner |\n"
                "|---|---|---|---|---|\n",
                encoding="utf-8",
            )

            with patch.object(workflow, "CURRENT_SPRINT", current):
                with self.assertRaises(SystemExit):
                    workflow.parse_current_sprint()

    def test_workspace_release_versions_move_in_lockstep(self) -> None:
        root = tomllib.loads((workflow.REPO / "Cargo.toml").read_text(encoding="utf-8"))
        workspace = root["workspace"]
        version = workspace["package"]["version"]

        for name in (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx",
            "rdocx-layout",
            "rdocx-pdf",
            "rdocx-html",
        ):
            self.assertEqual(workspace["dependencies"][name]["version"], version)

        wasm = tomllib.loads(
            (workflow.REPO / "crates/rdocx-wasm/Cargo.toml").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual(wasm["package"]["version"], {"workspace": True})
        self.assertFalse(wasm["package"]["publish"])

    def assert_stable_collaboration_release_notes_contract(
        self, changelog: str
    ) -> None:
        notes = workflow.render_release_notes(changelog, "v0.8.0")
        added = notes.split("### Added\n\n", 1)[1].split("\n### Fixed", 1)[0]
        for claim in (
            "comments and threaded conversations",
            "content controls to namespace-aware custom XML",
            "bookmarks and resolve `REF` and `PAGEREF` cross-references",
            "Inspect tracked revisions",
            "accept or reject all or a filtered selection",
            "Render accepted or tracked revision views",
            "document-protection intent",
        ):
            self.assertIn(claim, added, claim)

        contributors = notes.split("### Contributors\n\n", 1)[1]
        for credit in (
            "@emptinessform",
            "Issue 37 complete-layout report",
            "Issue 39 relayout measurements",
        ):
            self.assertIn(credit, contributors, credit)

    def test_v0_8_0_notes_cover_native_collaboration_tranche(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        self.assert_stable_collaboration_release_notes_contract(changelog)

    def test_v0_8_0_notes_reject_an_omitted_collaboration_capability(
        self,
    ) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        for claim in (
            "comments and threaded conversations",
            "content controls to namespace-aware custom XML",
            "bookmarks and resolve `REF` and `PAGEREF` cross-references",
            "Inspect tracked revisions",
            "accept or reject all or a filtered selection",
            "Render accepted or tracked revision views",
            "document-protection intent",
        ):
            mutated = changelog.replace(claim, "native collaboration capability", 1)
            self.assertNotEqual(mutated, changelog, claim)
            with self.subTest(claim=claim), self.assertRaises(AssertionError):
                self.assert_stable_collaboration_release_notes_contract(mutated)

    def test_v0_8_0_notes_reject_an_omitted_issue_reporter_credit(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        stable_notes = workflow.render_release_notes(changelog, "v0.8.0")
        for credit in (
            "@emptinessform",
            "Issue 37 complete-layout report",
            "Issue 39 relayout measurements",
        ):
            mutated_notes = stable_notes.replace(credit, "external report", 1)
            self.assertNotEqual(mutated_notes, stable_notes, credit)
            mutated = changelog.replace(stable_notes, mutated_notes, 1)
            with self.subTest(credit=credit), self.assertRaises(AssertionError):
                self.assert_stable_collaboration_release_notes_contract(mutated)

    def assert_v0_10_1_release_notes_truth_contract(self, changelog: str) -> str:
        notes = workflow.render_release_notes(changelog, "v0.10.1")
        for record in (
            "https://github.com/tensorbee/rdocx/issues/44",
            "https://github.com/tensorbee/rdocx/pull/45",
            "https://github.com/tensorbee/rdocx/issues/46",
            "https://github.com/tensorbee/rdocx/pull/47",
            "https://github.com/tensorbee/rdocx/pull/48",
            "https://github.com/tensorbee/rdocx/pull/49",
            "https://github.com/tensorbee/rdocx/pull/50",
            "https://github.com/tensorbee/rdocx/pull/51",
            "https://github.com/tensorbee/rdocx/pull/52",
        ):
            self.assertEqual(notes.count(record), 2, record)
        for contributor in ("@emptinessform", "@pedroassumpcao"):
            self.assertGreaterEqual(notes.count(contributor), 1, contributor)

        highlights = notes.split("### Highlights\n\n", 1)[1].split(
            "\n### Added", 1
        )[0]
        highlight_paragraphs = [
            " ".join(paragraph.split()) for paragraph in highlights.split("\n\n")
        ]
        self.assertEqual(
            highlight_paragraphs[1],
            "This patch release recovers the complete stable family after v0.10.0 "
            "published only `rdocx-opc` and `rdocx-oxml`, then stopped during "
            "`rdocx-layout` package verification. Version 0.10.1 is the first "
            "complete stable family carrying the S56 outcome.",
        )

        compatibility = notes.split("### Compatibility\n\n", 1)[1].split(
            "\n### Contributors", 1
        )[0]
        compatibility_paragraphs = [
            " ".join(paragraph.split())
            for paragraph in compatibility.split("\n\n")
        ]
        self.assertEqual(
            compatibility_paragraphs[1],
            "The immutable v0.10.0 attempt contains only `rdocx-opc` and "
            "`rdocx-oxml`. Callers should select 0.10.1 for a coherent "
            "seven-package stable graph. No v0.10.0 tag or registry entry was "
            "moved, replaced, or reused.",
        )

        contributor_paragraphs = [
            " ".join(paragraph.split())
            for paragraph in notes.split("### Contributors\n\n", 1)[1].split(
                "\n\n"
            )
        ]
        self.assertEqual(
            contributor_paragraphs[0],
            "Atul Sharma maintained the release. Thanks to `@emptinessform` "
            "for the caller font-alias report and "
            "reference implementation in [Issue "
            "44](https://github.com/tensorbee/rdocx/issues/44) and [PR "
            "45](https://github.com/tensorbee/rdocx/pull/45), and for the editor "
            "performance measurements and migration evidence in [Issue "
            "46](https://github.com/tensorbee/rdocx/issues/46).",
        )
        self.assertEqual(
            contributor_paragraphs[1],
            "Thanks to `@pedroassumpcao` for the ordered cell, run, paragraph, "
            "and hyperlink reader designs in [PR "
            "47](https://github.com/tensorbee/rdocx/pull/47), [PR "
            "48](https://github.com/tensorbee/rdocx/pull/48), and [PR "
            "49](https://github.com/tensorbee/rdocx/pull/49), the unsupported "
            "XML facts in [PR 50](https://github.com/tensorbee/rdocx/pull/50), "
            "producer-defined numbering preservation in [PR "
            "51](https://github.com/tensorbee/rdocx/pull/51), and fail-closed "
            "text decoding in [PR 52](https://github.com/tensorbee/rdocx/pull/52).",
        )
        direct_classification = (
            "No named external patch landed directly. Each named report or "
            "proposal landed through the hardened equivalent described above so "
            "that current namespace, non-exhaustive API, bounded-allocation, "
            "diagnostic, and compatibility contracts remain intact."
        )
        self.assertEqual(contributor_paragraphs[2], direct_classification)
        self.assertEqual(" ".join(contributor_paragraphs).count("landed directly"), 1)
        return notes

    def assert_v0_11_1_release_notes_truth_contract(self, changelog: str) -> str:
        notes = workflow.render_release_notes(changelog, "v0.11.1")
        normalized_notes = " ".join(notes.split())
        records = (
            "https://github.com/tensorbee/rdocx/issues/53",
            "https://github.com/tensorbee/rdocx/issues/54",
            "https://github.com/tensorbee/rdocx/pull/55",
            "https://github.com/tensorbee/rdocx/pull/56",
            "https://github.com/tensorbee/rdocx/pull/57",
            "https://github.com/tensorbee/rdocx/pull/58",
        )
        for record in records:
            self.assertEqual(notes.count(record), 2, record)
        for contributor in ("@emptinessform", "@pedroassumpcao"):
            self.assertGreaterEqual(notes.count(contributor), 1, contributor)
        for source_sha in (
            "056d48fdf23f35e3538ef3d6ff78cf9e3863e3a5",
            "8b79c4cd0452defafe0a58e86b332c98e7fe52d7",
            "44498f042a2290ef40c7a6c26025f38e38e9ce2a",
            "c8fed1d1268fd765d602bac2da6524900c1c1cfd",
        ):
            self.assertEqual(notes.count(source_sha), 1, source_sha)
        for claim in (
            "700-paragraph note and header or footer workloads",
            "22 MiB caller-font workload",
            "whole-valued decimal table measurements",
            "tracked table-grid history",
            "legacy VML reader classification",
            "locked Word fidelity dependency preparation",
            "No named external patch landed directly",
            "Both issues remain open after their release-bound thank-yous",
            "All four pull requests remain open after their release-bound thank-yous",
        ):
            self.assertIn(claim, normalized_notes, claim)
        self.assertEqual(notes.count("`rdocx-opc@0.11.0`"), 2)
        self.assertEqual(notes.count("`rdocx-oxml@0.11.0`"), 2)
        for absent in (
            "rdocx-layout@0.11.0",
            "rdocx-html@0.11.0",
            "rdocx-pdf@0.11.0",
            "rdocx@0.11.0",
            "rdocx-cli@0.11.0",
        ):
            self.assertNotIn(absent, notes)
        self.assertNotIn("renders legacy VML horizontal rules", notes)
        self.assertIn(
            "callers constructing full `TextSegment` literals must initialize "
            "the `direction` field",
            normalized_notes,
        )
        return notes

    def assert_v0_12_1_release_notes_truth_contract(self, changelog: str) -> str:
        notes = workflow.render_release_notes(changelog, "v0.12.0")
        normalized_notes = " ".join(notes.split())
        records = (
            "https://github.com/tensorbee/rdocx/pull/61",
            "https://github.com/tensorbee/rdocx/pull/62",
            "https://github.com/tensorbee/rdocx/pull/63",
            "https://github.com/tensorbee/rdocx/pull/64",
            "https://github.com/tensorbee/rdocx/issues/65",
            "https://github.com/tensorbee/rdocx/issues/66",
            "https://github.com/tensorbee/rdocx/issues/67",
        )
        for record in records:
            self.assertEqual(notes.count(record), 2, record)
        for contributor in ("@pedroassumpcao", "@emptinessform"):
            self.assertGreaterEqual(notes.count(contributor), 1, contributor)
        for claim in (
            "relationship-safe hyperlink and drawing reader design",
            "document and table completeness design",
            "numbering and effective formatting design",
            "tracked insertion and field safety design",
            "note-reference cache report",
            "ordinary-prose restart report",
            "page-spanning paragraph regression report",
            "No named external patch landed directly",
            "Each contribution landed through a reviewed hardened equivalent",
            "The four pull requests and Issues 65 and 66 remain closed",
            "Issue 67 remains open",
        ):
            self.assertIn(claim, normalized_notes, claim)
        for package in (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        ):
            self.assertIn(f"`{package}`", notes, package)
        self.assertIn("shared OOXML 0.9.0 family", normalized_notes)
        self.assertIn("`rdocx-wasm@0.12.0` is not a crates.io package", normalized_notes)
        self.assertNotIn("rpptx-v0.9.0", notes)
        return notes

    def assert_v0_13_0_release_notes_truth_contract(self, changelog: str) -> str:
        notes = workflow.render_release_notes(changelog, "v0.13.0")
        normalized_notes = " ".join(notes.split())
        for claim in (
            "M22 Word-depth boundary",
            "OfficeMath",
            "MathML and LaTeX",
            "dynamic table-of-contents rebuilding",
            "sectioned mail merge",
            "VBA, OLE, and ActiveX",
            "DOCX, DOCM, DOTX, and DOTM",
            "Flat OPC",
            "MHTML",
            "shared `oxml-core` validator",
            "separately published shared OOXML 0.10.0 family",
            "additive pre-1.0 surfaces",
            "does not remove macros",
            "No external issue or pull request belongs to the selected stable-family",
        ):
            self.assertIn(claim, normalized_notes, claim)
        for package in (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        ):
            self.assertIn(f"`{package}`", notes, package)
        self.assertIn("`rdocx-wasm@0.13.0` is not a crates.io package", normalized_notes)
        self.assertIn("Atul Sharma maintained the release", normalized_notes)
        self.assertNotIn("github.com/tensorbee/rdocx/issues/", notes)
        self.assertNotIn("github.com/tensorbee/rdocx/pull/", notes)
        self.assertNotIn("rpptx-v0.10.0", notes)
        return notes

    def assert_v0_13_1_release_notes_truth_contract(self, changelog: str) -> str:
        notes = workflow.render_release_notes(changelog, "v0.13.1")
        normalized_notes = " ".join(notes.split())
        for claim in (
            "M22 Word-depth boundary",
            "immutable v0.13.0 attempt",
            "shared OOXML 0.11.0 family",
            "No external issue or pull request belongs to the selected stable-family",
        ):
            self.assertIn(claim, normalized_notes, claim)
        for package in (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        ):
            self.assertIn(f"`{package}`", notes, package)
        self.assertIn("`rdocx-wasm@0.13.1` is not a crates.io package", normalized_notes)
        self.assertIn("Atul Sharma maintained the release", normalized_notes)
        self.assertNotIn("github.com/tensorbee/rdocx/issues/", notes)
        self.assertNotIn("github.com/tensorbee/rdocx/pull/", notes)
        self.assertNotIn("rpptx-v0.11.0", notes)
        return notes

    def test_stable_release_family_is_prepared_at_0_15_0(self) -> None:
        expected_version = "0.19.0"
        stable_members = (
            "oxml-py-support",
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx",
            "rdocx-layout",
            "rdocx-pdf",
            "rdocx-html",
            "rdocx-py",
            "rdocx-cli",
            "rdocx-wasm",
        )
        stable_pins = (
            "oxml-py-support",
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx",
            "rdocx-layout",
            "rdocx-pdf",
            "rdocx-html",
            "rdocx-py",
        )
        stable_publishable = {
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        }
        incubating_members = (
            "rpptx-py",
            "oxml-core",
            "oxml-drawing",
            "oxml-layout",
            "oxml-media",
            "oxml-opc",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx",
            "rpptx-cli",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-oxml",
            "rpptx-render",
            "rpptx-wasm",
        )

        root_text = (workflow.REPO / "Cargo.toml").read_text(encoding="utf-8")
        root = tomllib.loads(root_text)
        workspace = root["workspace"]
        self.assertEqual(workspace["package"]["version"], expected_version)
        dependencies = workspace["dependencies"]
        for name in stable_pins:
            self.assertEqual(dependencies[name]["version"], expected_version, name)

        lock = tomllib.loads((workflow.REPO / "Cargo.lock").read_text(encoding="utf-8"))
        lock_versions = {
            package["name"]: package["version"]
            for package in lock["package"]
            if package["name"] in stable_members
        }
        self.assertEqual(set(lock_versions), set(stable_members))
        for name in stable_members:
            self.assertEqual(lock_versions[name], expected_version, name)

        publishable = set()
        for name in stable_members:
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(manifest["package"]["version"], {"workspace": True})
            if manifest["package"].get("publish", True):
                publishable.add(name)
        self.assertEqual(publishable, stable_publishable)

        for name in ("rdocx-py",):
            pyproject = tomllib.loads(
                (workflow.REPO / f"crates/{name}/pyproject.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(pyproject["project"]["version"], expected_version, name)

        rpptx_pyproject = tomllib.loads(
            (workflow.REPO / "crates/rpptx-py/pyproject.toml").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual(rpptx_pyproject["project"]["version"], "0.17.1")

        migration = (
            workflow.REPO / "docs/hld/11-migration-plan.md"
        ).read_text(encoding="utf-8")
        self.assertNotIn("then stop publishing", migration)
        self.assertIn(
            "Both deprecated shims continue to publish with each coherent "
            "stable train",
            migration,
        )

        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(encoding="utf-8")
        self.assertEqual(
            ci.count(
                'verify_package "$package_root/rdocx-wasm" '
                f'"@tensorbee-io/rdocx-wasm" "{expected_version}" "rdocx_wasm" "v{expected_version}"'
            ),
            1,
        )
        wasm_source = (workflow.REPO / "crates/rdocx-wasm/src/lib.rs").read_text(
            encoding="utf-8"
        )
        for dependency in ("rdocx", "rdocx-layout"):
            self.assertEqual(
                wasm_source.count(
                    f'{dependency} = {{ path = \\"crates/{dependency}\\", '
                    f'version = \\"{expected_version}\\", '
                    'default-features = false }'
                ),
                1,
                dependency,
            )

        readme_requirements = {
            "README.md": ('rdocx = "0.19.0"', 'version = "0.19.0"'),
            "crates/rdocx-cli/README.md": ("--version '^0.19.0'",),
            "crates/rdocx-html/README.md": ('rdocx-html = "0.19.0"',),
            "crates/rdocx-layout/README.md": ('rdocx-layout = "0.19.0"',),
            "crates/rdocx-opc/README.md": ('rdocx-opc = "0.19.0"',),
            "crates/rdocx-oxml/README.md": ('rdocx-oxml = "0.19.0"',),
            "crates/rdocx-pdf/README.md": ('rdocx-pdf = "0.19.0"',),
        }
        for path, requirements in readme_requirements.items():
            text = (workflow.REPO / path).read_text(encoding="utf-8")
            for requirement in requirements:
                self.assertIn(requirement, text, path)

        readme_gate = (workflow.REPO / "scripts/readme_doctests.py").read_text(
            encoding="utf-8"
        )
        for path, requirements in readme_requirements.items():
            for requirement in requirements:
                self.assertEqual(readme_gate.count(requirement), 1, path)

        for name in incubating_members:
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            expected_incubating_version = "0.17.1"
            self.assertEqual(manifest["package"]["version"], expected_incubating_version, name)
            self.assertIs(
                manifest["package"].get("publish", True),
                name not in ("rpptx-py", "rpptx-wasm"),
                name,
            )

        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assert_publish_workflow_contract(publish)
        self.assertEqual(
            publish.count('unified-release-family "${{ github.ref_name }}"'),
            2,
        )

        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = self.assert_s73_release_notes_truth_contract(changelog, "v0.14.0")
        self.assertIn("shared OOXML 0.12.1 family", " ".join(notes.split()))

    def test_release_notes_v0_13_1_cover_recovery_and_word_outcomes(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        self.assert_v0_13_1_release_notes_truth_contract(changelog)

    def test_immutable_release_notes_v0_13_0_remain_recorded(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        self.assert_v0_13_0_release_notes_truth_contract(changelog)

    S73_RELEASE_INVENTORY = {
        "v0.14.0": (
            {69, 72, 73, 74, 75, 76, 83, 84, 85, 86, 88, 89, 90, 93, 94, 95, 96,
             97, 98, 99, 100, 115, 116, 117, 118, 119, 121},
            {71, 77, 78, 79, 80, 101, 102, 103, 104, 106, 107, 108, 109, 110,
             111, 112, 113, 114, 122, 123},
            {"chevinbrown", "emptinessform", "hadim", "pedroassumpcao"},
        ),
        "rpptx-v0.12.1": (
            {74, 76, 88, 91, 92, 93, 100, 119, 120, 121},
            {71, 102, 105, 123},
            {"chevinbrown", "hadim"},
        ),
        "py-rdocx-v0.14.0": (
            {75, 83, 84, 85, 86, 88, 89, 90, 93, 94, 95, 96, 97, 98, 115, 116,
             117, 118, 119, 121},
            {101, 102, 103, 104, 106, 107, 108, 109, 110, 111, 112, 113, 114,
             122},
            {"hadim", "pedroassumpcao"},
        ),
        "py-rpptx-v0.12.1": (
            {91, 92, 119, 120, 121},
            {105},
            {"hadim"},
        ),
    }

    S73_RELEASE_STORIES = {
        "v0.14.0": (
            "F-X087", "F-X088", "F-X090", "F-X091", "F-X092", "F-X093",
            "F-X094a", "F-X094b", "F-X095", "F-263", "F-X097", "F-X098",
            "F-X099", "F-X100", "F-X101", "F-X102", "F-X103", "F-X106a",
            "F-X106b", "F-X106c", "F-X107", "F-X108", "F-X109", "F-X110",
            "F-X111", "F-X112", "F-X113", "F-X114", "F-X115", "F-X116",
            "F-X117", "F-X119", "F-X120", "F-X121",
        ),
        "rpptx-v0.12.1": (
            "F-X087", "F-X092", "F-X094e", "F-263", "F-X101", "F-X104",
            "F-X105", "F-X111", "F-X117", "F-X118", "F-X119", "F-X121",
        ),
        "py-rdocx-v0.14.0": (
            "F-263", "F-X097", "F-X098", "F-X099", "F-X100", "F-X101",
            "F-X102", "F-X103", "F-X106a", "F-X106b", "F-X106c", "F-X107",
            "F-X108", "F-X109", "F-X110", "F-X113", "F-X114", "F-X115",
            "F-X116", "F-X117", "F-X119", "F-X120",
        ),
        "py-rpptx-v0.12.1": (
            "F-X104", "F-X105", "F-X117", "F-X118", "F-X119",
        ),
    }

    def assert_s73_release_notes_truth_contract(
        self, changelog: str, tag: str
    ) -> str:
        notes = workflow.render_release_notes(changelog, tag)
        issues, pulls, handles = self.S73_RELEASE_INVENTORY[tag]
        self.assertEqual(
            {int(number) for number in re.findall(r"rdocx/issues/(\d+)", notes)},
            issues,
            tag,
        )
        self.assertEqual(
            {int(number) for number in re.findall(r"rdocx/pull/(\d+)", notes)},
            pulls,
            tag,
        )
        contributors = notes.split("### Contributors\n\n", 1)[1]
        self.assertEqual(
            set(re.findall(r"\[@([A-Za-z0-9-]+)\]\(https://github\.com/\1\)", notes)),
            handles,
            tag,
        )
        for handle in handles:
            self.assertIn(f"[@{handle}](https://github.com/{handle})", contributors)
        for number in issues:
            self.assertIn(f"rdocx/issues/{number})", contributors, (tag, number))
        for number in pulls:
            self.assertIn(f"rdocx/pull/{number})", contributors, (tag, number))
        return notes

    def test_s73_release_contract_requires_four_version_aligned_families(
        self,
    ) -> None:
        stable_version = "0.19.0"
        incubating_version = "0.17.1"
        stable_publishable = {
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
        }
        incubating_publishable = {
            "oxml-core",
            "oxml-opc",
            "oxml-media",
            "oxml-layout",
            "oxml-drawing",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-render",
            "rpptx",
            "rpptx-cli",
        }
        root = tomllib.loads((workflow.REPO / "Cargo.toml").read_text(encoding="utf-8"))
        workspace_version = root["workspace"]["package"]["version"]
        self.assertEqual(workspace_version, stable_version)

        publishable: dict[str, str] = {}
        for member in root["workspace"]["members"]:
            manifest = tomllib.loads(
                (workflow.REPO / member / "Cargo.toml").read_text(encoding="utf-8")
            )
            package = manifest["package"]
            if not package.get("publish", True):
                continue
            version = package["version"]
            if version == {"workspace": True}:
                version = workspace_version
            publishable[package["name"]] = version
        self.assertEqual(set(publishable), stable_publishable | incubating_publishable)
        self.assertEqual(len(stable_publishable), 7)
        self.assertEqual(len(incubating_publishable), 15)
        for name in stable_publishable:
            self.assertEqual(publishable[name], stable_version, name)
        for name in incubating_publishable:
            self.assertEqual(publishable[name], incubating_version, name)

        for crate, distribution, version in (
            ("rdocx-py", "rdocx", stable_version),
            ("rpptx-py", "rpptx", incubating_version),
        ):
            project = tomllib.loads(
                (workflow.REPO / f"crates/{crate}/pyproject.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(project["project"]["name"], distribution)
            self.assertEqual(project["project"]["version"], version)
            self.assertEqual(publishable[distribution], version)

        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        tags = ("v0.14.0", "rpptx-v0.12.1", "py-rdocx-v0.14.0", "py-rpptx-v0.12.1")
        self.assertEqual(tuple(self.S73_RELEASE_INVENTORY), tags)
        for tag in tags:
            self.assertIsNotNone(workflow.RELEASE_TAG_RE.fullmatch(tag), tag)
            self.assert_s73_release_notes_truth_contract(changelog, tag)
        for tag in ("v0.14.0", "rpptx-v0.12.1"):
            notes = " ".join(workflow.render_release_notes(changelog, tag).split())
            self.assertIn("checksummed", notes, tag)
            self.assertIn("cargo binstall", notes, tag)
        for tag in ("py-rdocx-v0.14.0", "py-rpptx-v0.12.1"):
            notes = " ".join(workflow.render_release_notes(changelog, tag).split())
            self.assertIn("six `cp39-abi3` platform wheels", notes, tag)
            self.assertIn("one source distribution", notes, tag)

        plan = (workflow.REPO / ".claude/plans/F-X112-design.md").read_text(
            encoding="utf-8"
        )
        self.assertIn("through F-X122", " ".join(plan.split()))
        notified = set()
        for issues, pulls, _ in self.S73_RELEASE_INVENTORY.values():
            notified |= {("issues", number) for number in issues}
            notified |= {("pull", number) for number in pulls}

        # Each family's inventory must cover every GitHub record cited by the
        # stories that ship in it, independently of the notes checked above.
        story_pattern = r"^### (F-(?:X\d+[a-z]?|\d+)),.*?(?=^### |\Z)"
        backlog = (workflow.REPO / "docs/hld/14-development-backlog.md").read_text(
            encoding="utf-8"
        )
        as_built = (workflow.REPO / "docs/sprints/AS_BUILT.md").read_text(
            encoding="utf-8"
        )
        citations: dict[str, set[tuple[str, int]]] = {}
        for match in re.finditer(story_pattern, backlog, re.MULTILINE | re.DOTALL):
            citations.setdefault(match.group(1), set()).update(
                (kind, int(number))
                for kind, number in re.findall(
                    r"github\.com/tensorbee/rdocx/(issues|pull)/(\d+)",
                    match.group(0),
                )
            )
        sprints: dict[str, str] = {}
        for match in re.finditer(story_pattern, as_built, re.MULTILINE | re.DOTALL):
            entry = " ".join(match.group(0).split())
            sprint = re.search(r"\*\*Sprint\.\*\* (S\d+)", entry)
            if sprint is not None:
                sprints[match.group(1)] = sprint.group(1)
            for numbers in re.findall(
                r"\bPRs? (\d+(?:(?:,| and|, and| through) \d+)*)", entry
            ):
                pulls = {int(number) for number in re.findall(r"\d+", numbers)}
                for first, last in re.findall(r"(\d+) through (\d+)", numbers):
                    pulls.update(range(int(first), int(last) + 1))
                citations.setdefault(match.group(1), set()).update(
                    ("pull", number) for number in pulls
                )
        self.assertEqual(
            self.S73_RELEASE_STORIES.keys(), self.S73_RELEASE_INVENTORY.keys()
        )
        for tag, stories in self.S73_RELEASE_STORIES.items():
            issues, pulls, _ = self.S73_RELEASE_INVENTORY[tag]
            family = {("issues", number) for number in issues} | {
                ("pull", number) for number in pulls
            }
            for story in stories:
                with self.subTest(tag=tag, story=story):
                    if story != "F-X112":
                        self.assertIn(sprints.get(story), {"S71", "S72", "S73"})
                    self.assertTrue(citations.get(story), story)
                    self.assertEqual(citations[story] - family, set())
        self.assertEqual(
            {("issues", 115), ("issues", 121), ("pull", 122), ("pull", 123)}
            - notified,
            set(),
        )

    @unittest.skipUnless(
        os.environ.get("RDOCX_VERIFY_PUBLISHED_SHARED") == "1",
        "requires the separately published shared 0.12.1 family",
    )
    def test_prepared_rdocx_0_14_0_requires_published_shared_0_12_1(self) -> None:
        with tempfile.TemporaryDirectory(prefix="rdocx-registry-proof-") as temp:
            root = Path(temp)
            target = root / "package-target"

            def package_source(name: str, patches: dict[str, Path]) -> Path:
                command = [
                    "cargo",
                    "package",
                    "--locked",
                    "--allow-dirty",
                    "--no-verify",
                    "--package",
                    name,
                    "--target-dir",
                    str(target),
                ]
                for dependency, path in patches.items():
                    command.extend(
                        (
                            "--config",
                            f'patch.crates-io.{dependency}.path="{path}"',
                        )
                    )
                packaged = subprocess.run(
                    command,
                    cwd=workflow.REPO,
                    check=False,
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(
                    packaged.returncode,
                    0,
                    packaged.stdout + packaged.stderr,
                )
                archive = target / "package" / f"{name}-0.15.0.crate"
                self.assertTrue(archive.is_file(), archive)
                with tarfile.open(archive, mode="r:gz") as package:
                    package.extractall(target / "package", filter="data")
                source = target / "package" / f"{name}-0.15.0"
                self.assertTrue(source.is_dir(), source)
                return source

            rdocx_oxml = package_source("rdocx-oxml", {})
            source_patches = {"rdocx-oxml": workflow.REPO / "crates/rdocx-oxml"}
            rdocx_html = package_source("rdocx-html", source_patches)
            rdocx_layout = package_source("rdocx-layout", source_patches)
            rdocx_source = package_source(
                "rdocx",
                {
                    "rdocx-oxml": workflow.REPO / "crates/rdocx-oxml",
                    "rdocx-html": workflow.REPO / "crates/rdocx-html",
                    "rdocx-layout": workflow.REPO / "crates/rdocx-layout",
                },
            )

            normalized = tomllib.loads(
                (rdocx_source / "Cargo.toml").read_text(encoding="utf-8")
            )
            shared = (
                "oxml-chart",
                "oxml-core",
                "oxml-drawing",
                "oxml-layout",
                "oxml-media",
                "oxml-opc",
                "oxml-pdf",
                "oxml-sml",
            )
            for dependency in shared:
                requirement = normalized["dependencies"][dependency]
                self.assertEqual(requirement["version"], "0.12.1", dependency)
                self.assertNotIn("path", requirement, dependency)

            consumer = root / "consumer"
            (consumer / "src").mkdir(parents=True)
            (consumer / "Cargo.toml").write_text(
                "\n".join(
                    (
                        "[package]",
                        'name = "rdocx-registry-proof"',
                        'version = "0.0.0"',
                        'edition = "2024"',
                        "",
                        "[dependencies]",
                        f'rdocx = {{ path = "{rdocx_source}", default-features = false }}',
                        "",
                        "[patch.crates-io]",
                        f'rdocx-oxml = {{ path = "{rdocx_oxml}" }}',
                        f'rdocx-html = {{ path = "{rdocx_html}" }}',
                        f'rdocx-layout = {{ path = "{rdocx_layout}" }}',
                        "",
                    )
                ),
                encoding="utf-8",
            )
            (consumer / "src/lib.rs").write_text(
                "pub fn package_class() -> rdocx::WordPackageClass {\n"
                "    rdocx::Document::new().package_class().unwrap()\n"
                "}\n",
                encoding="utf-8",
            )
            env = os.environ.copy()
            env["CARGO_HOME"] = str(root / "cargo-home")
            env["CARGO_TARGET_DIR"] = str(root / "consumer-target")
            checked = subprocess.run(
                ("cargo", "check", "--manifest-path", str(consumer / "Cargo.toml")),
                cwd=consumer,
                env=env,
                check=False,
                capture_output=True,
                text=True,
            )
            self.assertEqual(checked.returncode, 0, checked.stdout + checked.stderr)
            metadata = subprocess.run(
                (
                    "cargo",
                    "metadata",
                    "--format-version",
                    "1",
                    "--manifest-path",
                    str(consumer / "Cargo.toml"),
                ),
                cwd=consumer,
                env=env,
                check=False,
                capture_output=True,
                text=True,
            )
            self.assertEqual(metadata.returncode, 0, metadata.stdout + metadata.stderr)
            packages = json.loads(metadata.stdout)["packages"]
            for dependency in shared:
                matches = [package for package in packages if package["name"] == dependency]
                self.assertTrue(matches, dependency)
                for package in matches:
                    self.assertEqual(package["version"], "0.12.1", dependency)
                    self.assertTrue(
                        package["source"].startswith("registry+"),
                        (dependency, package["source"]),
                    )

    @unittest.skipUnless(
        os.environ.get("RDOCX_VERIFY_PUBLISHED_SHARED") == "1",
        "requires the separately published shared 0.10.0 family",
    )
    def test_prepared_rdocx_layout_0_13_0_requires_published_oxml_layout_0_10_0(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory(prefix="rdocx-layout-package-") as temp:
            target = Path(temp) / "target"
            packaged = subprocess.run(
                (
                    "cargo",
                    "package",
                    "--locked",
                    "--allow-dirty",
                    "--config",
                    'patch.crates-io.rdocx-oxml.path="crates/rdocx-oxml"',
                    "--package",
                    "rdocx-layout",
                    "--target-dir",
                    str(target),
                ),
                cwd=workflow.REPO,
                check=False,
                capture_output=True,
                text=True,
            )
            self.assertEqual(
                packaged.returncode,
                0,
                packaged.stdout + packaged.stderr,
            )
            archive = target / "package" / "rdocx-layout-0.13.0.crate"
            self.assertTrue(archive.is_file(), archive)
            with tarfile.open(archive, mode="r:gz") as package:
                normalized = package.extractfile(
                    "rdocx-layout-0.13.0/Cargo.toml"
                )
                self.assertIsNotNone(normalized)
                manifest = tomllib.loads(normalized.read().decode("utf-8"))
            dependency = manifest["dependencies"]["oxml-layout"]
            self.assertEqual(dependency["version"], "0.10.0")
            self.assertNotIn("path", dependency)

            verified_manifest = target / "package" / "rdocx-layout-0.13.0" / "Cargo.toml"
            self.assertTrue(verified_manifest.is_file(), verified_manifest)
            resolved = subprocess.run(
                (
                    "cargo",
                    "tree",
                    "--manifest-path",
                    str(verified_manifest),
                    "--config",
                    f'patch.crates-io.rdocx-oxml.path="{workflow.REPO / "crates/rdocx-oxml"}"',
                    "--edges",
                    "normal",
                    "--prefix",
                    "none",
                ),
                cwd=verified_manifest.parent,
                check=False,
                capture_output=True,
                text=True,
            )
        self.assertEqual(resolved.returncode, 0, resolved.stdout + resolved.stderr)
        self.assertIn("rdocx-layout v0.13.0", resolved.stdout + resolved.stderr)
        self.assertIn("oxml-layout v0.10.0", resolved.stdout + resolved.stderr)

    def test_immutable_rdocx_layout_0_10_1_published_locked_graph_remains_at_oxml_layout_0_6_0(
        self,
    ) -> None:
        import urllib.request

        # Fresh unlocked resolution is unavailable after the zip8 releases were yanked.
        # Authenticate the actual published lock instead of inventing a consumer lock.
        with tempfile.TemporaryDirectory(prefix="rdocx-layout-registry-") as temp:
            root = Path(temp)
            url = "https://static.crates.io/crates/rdocx-layout/rdocx-layout-0.10.1.crate"
            with urllib.request.urlopen(url, timeout=60) as response:
                archive = response.read(10 * 1024 * 1024 + 1)
            self.assertLessEqual(len(archive), 10 * 1024 * 1024)
            self.assertEqual(
                hashlib.sha256(archive).hexdigest(),
                "aa4ce415bd91317fd1475f6cb197486b6f637e7b86a5cae542dfdff54ad122df",
            )
            with tarfile.open(fileobj=io.BytesIO(archive), mode="r:gz") as package:
                members = package.getmembers()
                names = [member.name for member in members]
                self.assertEqual(len(names), len(set(names)))
                for member in members:
                    self.assertTrue(member.isfile(), member.name)
                    self.assertTrue(member.name.startswith("rdocx-layout-0.10.1/"))
                    self.assertNotIn("\\", member.name)
                    self.assertFalse({"", ".", ".."} & set(member.name.split("/")))
                package.extractall(root, filter="data")
            published = root / "rdocx-layout-0.10.1"
            expected = {
                "Cargo.toml": "46bfee891aa2cb53a94a9a0427d2beab39110e46f6beb7162d1d6f238f6f0184",
                "Cargo.toml.orig": "4d94ac7caae034064096c0b4150bb4e087cd135bd0fe45659a4c4e759a7857d5",
                "Cargo.lock": "e14d94bfbc7be2deafe14396119860c6990a93b9e9961b326a24ed54a8f846ae",
            }
            original = {name: (published / name).read_bytes() for name in expected}
            self.assertEqual(
                {name: hashlib.sha256(data).hexdigest() for name, data in original.items()},
                expected,
            )
            manifest = tomllib.loads(original["Cargo.toml"].decode("utf-8"))
            self.assertEqual(manifest["dependencies"]["oxml-layout"]["version"], "0.6.0")
            self.assertNotIn("path", manifest["dependencies"]["oxml-layout"])
            env = {name: os.environ[name] for name in (
                "HOME", "USER", "LOGNAME", "PATH", "RUSTUP_HOME", "RUSTUP_TOOLCHAIN",
                "SYSTEMROOT", "SystemRoot", "WINDIR", "USERPROFILE", "HOMEDRIVE",
                "HOMEPATH", "APPDATA", "LOCALAPPDATA", "COMSPEC", "PATHEXT",
            ) if name in os.environ}
            env.update(CARGO_HOME=str(root / "cargo-home"),
                       CARGO_TARGET_DIR=str(root / "unused-target"),
                       CARGO_NET_OFFLINE="false")
            common = ("--locked", "--manifest-path", str(published / "Cargo.toml"))
            tree = subprocess.run(
                ("cargo", "tree", *common, "--edges", "normal", "--prefix", "none",
                 "--package", "rdocx-layout@0.10.1"),
                cwd=published, env=env, check=False, capture_output=True, text=True,
            )
            self.assertEqual(tree.returncode, 0, tree.stdout + tree.stderr)
            self.assertIn("rdocx-layout v0.10.1", tree.stdout)
            self.assertIn("oxml-layout v0.6.0", tree.stdout)
            self.assertNotIn("oxml-layout v0.7.0", tree.stdout)
            metadata = subprocess.run(
                ("cargo", "metadata", *common, "--format-version", "1"),
                cwd=published, env=env, check=False, capture_output=True, text=True,
            )
            self.assertEqual(metadata.returncode, 0, metadata.stdout + metadata.stderr)
            graph = json.loads(metadata.stdout)
            packages = {package["id"]: package for package in graph["packages"]}
            nodes = {node["id"]: node for node in graph["resolve"]["nodes"]}
            root_id = graph["resolve"]["root"]
            self.assertIsNotNone(root_id)
            self.assertEqual(packages[root_id]["name"], "rdocx-layout")
            self.assertEqual(packages[root_id]["version"], "0.10.1")
            self.assertIsNone(packages[root_id]["source"])
            self.assertEqual(Path(packages[root_id]["manifest_path"]), published / "Cargo.toml")
            layout_edges = [packages[dependency["pkg"]]
                            for dependency in nodes[root_id]["deps"]
                            if packages[dependency["pkg"]]["name"] == "oxml-layout"
                            and any(kind["kind"] is None for kind in dependency["dep_kinds"])]
            self.assertEqual([(package["name"], package["version"]) for package in layout_edges],
                             [("oxml-layout", "0.6.0")])
            reachable = set()
            pending = [root_id]
            while pending:
                package_id = pending.pop()
                if package_id in reachable:
                    continue
                reachable.add(package_id)
                pending.extend(dependency["pkg"] for dependency in nodes[package_id]["deps"]
                               if any(kind["kind"] is None for kind in dependency["dep_kinds"]))
            normal = [packages[package_id] for package_id in reachable]
            self.assertTrue(any(package["name"] == "oxml-layout" and package["version"] == "0.6.0"
                                for package in normal))
            self.assertFalse(any(package["name"] == "oxml-layout" and package["version"] == "0.7.0"
                                 for package in normal))
            for package_id in reachable - {root_id}:
                self.assertEqual(packages[package_id]["source"],
                                 "registry+https://github.com/rust-lang/crates.io-index")
            self.assertEqual({name: (published / name).read_bytes() for name in expected}, original)
            self.assertFalse((root / "unused-target").exists())

    def test_release_notes_v0_10_1_reconcile_release_inventory(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = self.assert_v0_10_1_release_notes_truth_contract(changelog)
        normalized_notes = " ".join(notes.split())
        for addition in (
            "exact selected pages",
            "opaque or transparent PNG",
            "quality-controlled JPEG",
            "deterministic multi-page TIFF",
            "native Word, Python",
            "Word and PowerPoint CLI paths",
        ):
            self.assertIn(addition, normalized_notes, addition)

    def test_release_notes_v0_11_1_reconcile_release_inventory(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = self.assert_v0_11_1_release_notes_truth_contract(changelog)
        normalized = " ".join(notes.split())
        for claim in (
            "conditional hyphenation",
            "Arabic, Devanagari, Thai, and Simplified Chinese",
            "paragraph and run direction",
            "bounded restart pagination",
            "published shared 0.8.0 family",
            "Python, WASM, npm, and PyPI publication authority is unchanged",
        ):
            self.assertIn(claim, normalized, claim)

    def test_release_notes_v0_11_1_reject_partial_or_notification_drift(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = self.assert_v0_11_1_release_notes_truth_contract(changelog)
        mutations = (
            notes.replace(
                "`rdocx-oxml@0.11.0`.",
                "`rdocx-oxml@0.11.0` and `rdocx-layout@0.11.0`.",
                1,
            ),
            notes.replace(
                "Both issues remain open",
                "Both issues are closed",
                1,
            ),
            notes.replace(
                "All four pull requests remain open",
                "All four pull requests are closed",
                1,
            ),
        )
        for mutated_notes in mutations:
            self.assertNotEqual(mutated_notes, notes)
            mutated = changelog.replace(notes, mutated_notes, 1)
            with self.assertRaises(AssertionError):
                self.assert_v0_11_1_release_notes_truth_contract(mutated)

    def test_release_notes_v0_10_1_reject_reversed_landing_truth(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        stable_notes = workflow.render_release_notes(changelog, "v0.10.1")
        mutated_notes = stable_notes.replace(
            "No named external patch landed directly.",
            "A named external patch landed directly.",
            1,
        )
        self.assertNotEqual(mutated_notes, stable_notes)
        mutated = changelog.replace(stable_notes, mutated_notes, 1)
        with self.assertRaises(AssertionError):
            self.assert_v0_10_1_release_notes_truth_contract(mutated)

    def test_release_notes_v0_10_1_reject_expanded_partial_inventory(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        stable_notes = workflow.render_release_notes(changelog, "v0.10.1")
        mutated_notes = stable_notes.replace(
            "contains only `rdocx-opc` and `rdocx-oxml`.",
            "contains only `rdocx-opc`, `rdocx-oxml`, and `rdocx-layout`.",
            1,
        )
        self.assertNotEqual(mutated_notes, stable_notes)
        mutated = changelog.replace(stable_notes, mutated_notes, 1)
        with self.assertRaises(AssertionError):
            self.assert_v0_10_1_release_notes_truth_contract(mutated)

    def test_release_notes_v0_10_1_reject_swapped_contributor_credits(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        stable_notes = workflow.render_release_notes(changelog, "v0.10.1")
        mutated_notes = stable_notes.replace(
            "@emptinessform", "@credit-swap", 1
        ).replace(
            "@pedroassumpcao", "@emptinessform", 1
        ).replace(
            "@credit-swap", "@pedroassumpcao", 1
        )
        self.assertNotEqual(mutated_notes, stable_notes)
        mutated = changelog.replace(stable_notes, mutated_notes, 1)
        with self.assertRaises(AssertionError):
            self.assert_v0_10_1_release_notes_truth_contract(mutated)

    def test_release_notes_v0_9_0_include_marked_content_migration(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = workflow.render_release_notes(changelog, "v0.9.0")
        compatibility = notes.split("### Compatibility\n\n", 1)[1].split(
            "\n### Contributors", 1
        )[0]
        for claim in (
            "`PositionedElement` remains non-exhaustive",
            "`PositionedElement::MarkedContent`",
            "`MarkedContent::children`",
            "`oxml_layout::walk`",
            "`PageFrame::elements`",
        ):
            self.assertIn(claim, compatibility, claim)

    def test_oxml_layout_readme_names_recursive_page_traversal(self) -> None:
        readme = (workflow.REPO / "crates/oxml-layout/README.md").read_text(
            encoding="utf-8"
        )
        for claim in (
            "`PageFrame::elements`",
            "`PositionedElement::MarkedContent`",
            "`MarkedContent::children`",
            "`oxml_layout::walk`",
        ):
            self.assertIn(claim, readme, claim)

    def test_readme_archive_gate_rejects_a_missing_local_patch(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        packages = metadata["packages"]
        self.assertTrue(readme_doctests.validate_local_patches(packages))

        without_oxml_core = tuple(
            patch_entry
            for patch_entry in readme_doctests.LOCAL_PATCHES
            if patch_entry[0] != "oxml-core"
        )
        errors = io.StringIO()
        with (
            patch.object(readme_doctests, "LOCAL_PATCHES", without_oxml_core),
            contextlib.redirect_stderr(errors),
        ):
            self.assertFalse(readme_doctests.validate_inventory())
        self.assertIn("('oxml-core', 'crates/oxml-core')", errors.getvalue())

        for target_kind in ("unset", "relative", "absolute"):
            with (
                self.subTest(target_kind=target_kind),
                tempfile.TemporaryDirectory() as directory,
            ):
                temporary = Path(directory)
                temporary_root = temporary / "repo"
                temporary_root.mkdir()
                root_archive = temporary_root / "target/package/oxml-core-0.15.0.crate"
                root_archive.parent.mkdir(parents=True)
                root_archive.write_bytes(b"stale root archive")
                environment = os.environ.copy()
                if target_kind == "unset":
                    environment.pop("CARGO_TARGET_DIR", None)
                    selected_target = temporary_root / "target"
                elif target_kind == "relative":
                    environment["CARGO_TARGET_DIR"] = "fresh-target"
                    selected_target = temporary_root / "fresh-target"
                else:
                    selected_target = temporary / "absolute-target"
                    environment["CARGO_TARGET_DIR"] = str(selected_target)
                selected_archive = selected_target / "package/oxml-core-0.15.0.crate"

                def produce_selected_archive(
                    command: list[str], **kwargs: object
                ) -> subprocess.CompletedProcess[str]:
                    self.assertEqual(command[:3], ["cargo", "package", "--locked"])
                    self.assertEqual(kwargs["cwd"], temporary_root)
                    selected_archive.parent.mkdir(parents=True, exist_ok=True)
                    selected_archive.write_bytes(b"fresh selected archive")
                    return subprocess.CompletedProcess(command, 0, stdout="", stderr="")

                with (
                    patch.dict(os.environ, environment, clear=True),
                    patch.object(readme_doctests, "REPO_ROOT", temporary_root),
                    patch.object(
                        readme_doctests.subprocess,
                        "run",
                        side_effect=produce_selected_archive,
                    ) as producer,
                ):
                    actual = readme_doctests.build_package_archive(
                        {"name": "oxml-core", "version": "0.15.0"}
                    )
                producer.assert_called_once()
                self.assertEqual(actual, selected_archive)
                self.assertEqual(actual.read_bytes(), b"fresh selected archive")
                if target_kind != "unset":
                    self.assertEqual(root_archive.read_bytes(), b"stale root archive")
                    selected_archive.unlink()
                    errors = io.StringIO()
                    with (
                        patch.dict(os.environ, environment, clear=True),
                        patch.object(readme_doctests, "REPO_ROOT", temporary_root),
                        patch.object(
                            readme_doctests.subprocess,
                            "run",
                            return_value=subprocess.CompletedProcess(
                                ["cargo", "package"], 0, stdout="", stderr=""
                            ),
                        ) as producer,
                        contextlib.redirect_stderr(errors),
                    ):
                        self.assertIsNone(
                            readme_doctests.build_package_archive(
                                {"name": "oxml-core", "version": "0.15.0"}
                            )
                        )
                    producer.assert_called_once()
                    self.assertIn(str(selected_archive), errors.getvalue())
                    self.assertEqual(root_archive.read_bytes(), b"stale root archive")

    def test_root_readme_ci_badge_reports_main_pushes(self) -> None:
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        ci = "https://github.com/tensorbee/rdocx/actions/workflows/ci.yml"
        self.assertIn(
            f"[![Main CI]({ci}/badge.svg?branch=main&event=push)]"
            f"({ci}?query=branch%3Amain+event%3Apush)",
            readme,
        )

    def test_root_readme_leads_with_proven_capabilities(self) -> None:
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        self.assertTrue(readme_doctests.validate_root_narrative(readme))
        mutations = (
            readme.replace(
                "## Built for complete document workflows",
                "## Capability status",
                1,
            ),
            readme.replace("integrated native document stack", "DOCX writer", 1),
            readme.replace("## Examples", "## Project status\n\n## Examples", 1),
        )
        for mutation in mutations:
            with self.subTest(mutation=mutation[:80]):
                self.assertFalse(readme_doctests.validate_root_narrative(mutation))

    def test_crate_readmes_present_capabilities_and_audience(self) -> None:
        self.assertTrue(readme_doctests.validate_crate_narratives())
        path = workflow.REPO / "crates/rpptx-py/README.md"
        readme = path.read_text(encoding="utf-8")
        mutations = (
            readme.replace("## Capabilities", "## Features", 1),
            readme.replace("## Use it when", "## Audience", 1),
            readme.replace("## Relationship", "## Internals", 1),
            readme.replace("## Example", "## Sample", 1),
            readme.replace(
                "creating,\nopening, editing, and saving",
                "reading, editing, and rendering",
                1,
            ),
        )
        for mutation in mutations:
            with self.subTest(mutation=mutation[:80]):
                self.assertFalse(
                    readme_doctests.validate_crate_narratives({path: mutation})
                )

    def test_all_readme_local_links_resolve(self) -> None:
        self.assertTrue(readme_doctests.validate_all_local_links())
        path = workflow.REPO / "crates/rdocx-layout/README.md"
        readme = path.read_text(encoding="utf-8")
        broken_path = f"{readme}\n[missing](missing.md)\n"
        broken_anchor = f"{readme}\n[missing](../../README.md#missing-anchor)\n"
        self.assertFalse(
            readme_doctests.validate_all_local_links({path: broken_path})
        )
        self.assertFalse(
            readme_doctests.validate_all_local_links({path: broken_anchor})
        )

    def test_root_readme_capability_claims_match_the_approved_matrix(self) -> None:
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        matrix = (
            workflow.REPO / "docs/hld/02-scope-and-non-goals.md"
        ).read_text(encoding="utf-8")
        self.assertTrue(
            readme_doctests.validate_root_capability_claims(readme, matrix)
        )
        mutations = (
            readme.replace(
                "| DOCX | Create, open, edit, validate, and save complete packages, with encryption and signing through opt-in features |",
                "| DOCX | Write packages |",
                1,
            ),
            readme.replace(
                "| Fixed output | PDF, PDF/A, PNG, JPEG, TIFF, and SVG |",
                "| DOCX | PDF, PDF/A, PNG, JPEG, TIFF, and SVG |",
                1,
            ),
        )
        for mutation in mutations:
            with self.subTest(mutation=mutation[:80]):
                self.assertFalse(
                    readme_doctests.validate_root_capability_claims(mutation, matrix)
                )
        matrix_mutation = matrix.replace("DOCX-080", "DOCX-999", 1)
        self.assertFalse(
            readme_doctests.validate_root_capability_claims(readme, matrix_mutation)
        )
        encrypted_matrix_mutation = matrix.replace("DOCX-002", "DOCX-999", 1)
        self.assertFalse(
            readme_doctests.validate_root_capability_claims(
                readme, encrypted_matrix_mutation
            )
        )

    def test_root_and_rpptx_security_features_are_explicit_opt_ins(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        root_readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        rpptx_readme = (workflow.REPO / "crates/rpptx/README.md").read_text(
            encoding="utf-8"
        )
        self.assertTrue(
            readme_doctests.validate_opt_in_security_claims(
                root_readme, rpptx_readme, metadata
            )
        )
        root_mutation = root_readme.replace(
            '["agile-encryption", "digital-signatures"]',
            '["agile-encryption"]',
            1,
        )
        self.assertFalse(
            readme_doctests.validate_opt_in_security_claims(
                root_mutation, rpptx_readme, metadata
            )
        )
        metadata_mutation = json.loads(json.dumps(metadata))
        for package in metadata_mutation["packages"]:
            if package["name"] == "rdocx":
                package["features"]["default"].append("digital-signatures")
                break
        self.assertFalse(
            readme_doctests.validate_opt_in_security_claims(
                root_readme, rpptx_readme, metadata_mutation
            )
        )

    def test_root_readme_versions_match_workspace_manifests(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        self.assertTrue(readme_doctests.validate_root_versions(readme, metadata))
        for requirement in (
            'rdocx = "0.19.0"',
            'rdocx = { version = "0.19.0", default-features = false }',
            "cargo install rdocx-cli --version '^0.19.0'",
        ):
            with self.subTest(requirement=requirement):
                mutation = readme.replace(
                    requirement, requirement.replace("0.19.0", "9.9.9")
                )
                self.assertFalse(
                    readme_doctests.validate_root_versions(mutation, metadata)
                )

    def test_root_readme_local_link_and_anchor_mutation_matrix(self) -> None:
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        self.assertTrue(readme_doctests.validate_local_links(readme))
        missing_path = f"{readme}\n[missing](missing-license)\n"
        missing_anchor = f"{readme}\n[missing](README.md#missing-anchor)\n"
        missing_badge_target = f"{readme}\n![missing](missing-badge-target)\n"
        self.assertFalse(readme_doctests.validate_local_links(missing_path))
        self.assertFalse(readme_doctests.validate_local_links(missing_anchor))
        self.assertFalse(readme_doctests.validate_local_links(missing_badge_target))

    def test_root_readme_approved_comparison_evidence_matrix(self) -> None:
        readme = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        self.assertTrue(readme_doctests.validate_comparison_evidence(readme))
        unapproved = readme.replace(
            "https://github.com/bokuweb/docx-rs",
            "https://example.com/docx-rs",
            1,
        )
        volatile = readme.replace(
            "Create and parse into the model used by its writer",
            "Most popular tool to create and parse into its writer model",
            1,
        )
        unsupported = readme.replace(
            "| [python-docx](https://python-docx.readthedocs.io/en/stable/user/documents.html) | Create, open, change, and save |",
            "| [python-docx](https://python-docx.readthedocs.io/en/stable/user/documents.html) | Execute macros |",
            1,
        )
        extra_row = readme.replace(
            "\nAmong these reviewed projects,",
            "\n| Extra | ND | ND | ND | ND | ND | ND | ND | ND |\n\nAmong these reviewed projects,",
            1,
        )
        short_extra_row = readme.replace(
            "\nAmong these reviewed projects,",
            "\n| Extra | ND | ND | ND | ND | ND | ND | ND |\n\nAmong these reviewed projects,",
            1,
        )
        broad_uniqueness = readme.replace("rdocx alone", "every project", 1)
        duplicate_evidence = readme.replace(
            "\n## Honest boundaries",
            "\n[duplicate evidence](https://github.com/tensorbee/rdocx)\n\n## Honest boundaries",
            1,
        )
        self.assertFalse(readme_doctests.validate_comparison_evidence(unapproved))
        self.assertFalse(readme_doctests.validate_comparison_evidence(volatile))
        self.assertFalse(readme_doctests.validate_comparison_evidence(unsupported))
        self.assertFalse(readme_doctests.validate_comparison_evidence(extra_row))
        self.assertFalse(readme_doctests.validate_comparison_evidence(short_extra_row))
        self.assertFalse(readme_doctests.validate_comparison_evidence(broad_uniqueness))
        self.assertFalse(readme_doctests.validate_comparison_evidence(duplicate_evidence))

    def test_measurement_rows_match_rederived_archive_footprint(self) -> None:
        for package in readme_doctests.ARCHIVE_MEASUREMENTS:
            recorded = readme_doctests.recorded_archive_measurement(
                readme_doctests.MEASUREMENT_ROWS[f"archive:{package}"]
            )
            self.assertIsNotNone(recorded, package)
            compressed, members, count = recorded
            self.assertLess(compressed, 10 * 1024 * 1024, package)
            self.assertGreater(members, 0, package)
            self.assertGreater(count, 0, package)
        with tempfile.TemporaryDirectory() as temp_dir:
            archive = Path(temp_dir) / "sample.crate"
            payload = b"measured bytes"
            with tarfile.open(archive, "w:gz") as package_archive:
                member = tarfile.TarInfo("sample/payload")
                member.size = len(payload)
                package_archive.addfile(member, io.BytesIO(payload))
            self.assertEqual(
                readme_doctests.archive_measurement(archive),
                (archive.stat().st_size, len(payload), 1),
            )
            clean_archive = Path(temp_dir) / "clean.crate"
            dirty_archive = Path(temp_dir) / "dirty.crate"
            clean_vcs = {
                "git": {"sha1": "1" * 40},
                "path_in_vcs": "crates/sample",
            }
            dirty_vcs = {
                "git": {"sha1": "2" * 40, "dirty": True},
                "path_in_vcs": "crates/sample",
            }
            for target, vcs_info in (
                (clean_archive, clean_vcs),
                (dirty_archive, dirty_vcs),
            ):
                with tarfile.open(target, "w:gz") as package_archive:
                    vcs_payload = json.dumps(vcs_info, indent=2).encode()
                    vcs_member = tarfile.TarInfo(
                        "sample-0.1.0/.cargo_vcs_info.json"
                    )
                    vcs_member.size = len(vcs_payload)
                    package_archive.addfile(vcs_member, io.BytesIO(vcs_payload))
                    payload_member = tarfile.TarInfo("sample-0.1.0/payload")
                    payload_member.size = len(payload)
                    package_archive.addfile(payload_member, io.BytesIO(payload))
            clean_measurement = readme_doctests.archive_measurement(clean_archive)
            dirty_measurement = readme_doctests.archive_measurement(dirty_archive)
            self.assertEqual(clean_measurement[1:], dirty_measurement[1:])
            self.assertLessEqual(
                abs(clean_measurement[0] - dirty_measurement[0]),
                readme_doctests.ARCHIVE_COMPRESSION_TOLERANCE_BYTES,
            )

    def test_measurement_speed_claims_never_exceed_the_gated_floor(self) -> None:
        thresholds = readme_doctests.performance_thresholds()
        self.assertTrue(readme_doctests.validate_speed_bounds(thresholds=thresholds))
        for measurement_id in readme_doctests.SPEED_MEASUREMENTS:
            weakened = dict(thresholds)
            if measurement_id.endswith("throughput"):
                weakened[measurement_id] = thresholds[measurement_id] - 1
            else:
                weakened[measurement_id] = thresholds[measurement_id] + 1
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertFalse(
                    readme_doctests.validate_speed_bounds(thresholds=weakened),
                    measurement_id,
                )
            with (
                patch.object(
                    readme_doctests,
                    "performance_thresholds",
                    return_value=weakened,
                ),
                patch.object(readme_doctests, "build_package_archive") as build,
                contextlib.redirect_stderr(io.StringIO()),
            ):
                self.assertFalse(readme_doctests.record_measurements())
                build.assert_not_called()
            rows = dict(readme_doctests.MEASUREMENT_ROWS)
            row = list(rows[measurement_id])
            if measurement_id.endswith("throughput"):
                row[1] = re.sub(
                    r"minimum [\d,]+", "minimum 999,999", row[1], count=1
                )
            else:
                row[1] = re.sub(
                    r"maximum [\d,]+", "maximum 1", row[1], count=1
                )
            rows[measurement_id] = tuple(row)
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertFalse(
                    readme_doctests.validate_speed_bounds(
                        rows=rows, thresholds=thresholds
                    ),
                    measurement_id,
                )

    def test_measurement_rows_require_complete_dated_provenance(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        root = workflow.REPO / "README.md"
        text = root.read_text(encoding="utf-8")
        mutations = (
            text.replace("| 2026-09-19 |", "|  |", 1),
            text.replace("| 2026-09-19 |", "| 19 September 2026 |", 1),
            text.replace("| 0.19.0 |", "| 9.9.9 |", 1),
            text.replace("| rdocx 0.14.0 |", "| rdocx 9.9.9 |", 1),
        )
        self.assertFalse(readme_doctests.valid_measurement_date("2026-99-99"))
        for mutation in mutations:
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertFalse(
                    readme_doctests.validate_measurement_evidence(
                        {root: mutation}, metadata
                    )
                )

    def test_measurement_pages_carry_exactly_their_approved_rows(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        root = workflow.REPO / "README.md"
        root_text = root.read_text(encoding="utf-8")
        missing = root_text.replace(
            readme_doctests.markdown_measurement_row(
                readme_doctests.MEASUREMENT_ROWS["layout-throughput"]
            )
            + "\n",
            "",
            1,
        )
        rdocx_pdf = workflow.REPO / "crates/rdocx-pdf/README.md"
        extra = rdocx_pdf.read_text(encoding="utf-8").replace(
            "\n## Use it when",
            "\n"
            + readme_doctests.markdown_measurement_row(
                readme_doctests.MEASUREMENT_ROWS["layout-throughput"]
            )
            + "\n\n## Use it when",
            1,
        )
        disagreement = root_text.replace(
            "observed 31,019.1 pages/s", "observed 31,019.2 pages/s", 1
        )
        for overrides in ({root: missing}, {rdocx_pdf: extra}, {root: disagreement}):
            with contextlib.redirect_stderr(io.StringIO()):
                self.assertFalse(
                    readme_doctests.validate_measurement_evidence(overrides, metadata)
                )

    def test_deferred_measurements_stay_absent_and_tracked(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        self.assertNotIn("recorded", readme_doctests.MEASUREMENT_TIERS.values())
        tiers = dict(readme_doctests.MEASUREMENT_TIERS)
        tiers["archive:oxml-chart"] = "recorded"
        with (
            patch.object(readme_doctests, "MEASUREMENT_TIERS", tiers),
            contextlib.redirect_stderr(io.StringIO()),
        ):
            self.assertFalse(
                readme_doctests.validate_measurement_evidence(metadata=metadata)
            )
        markers = (*readme_doctests.DEFERRED_MEASUREMENT_MARKERS, "missing follow-up")
        with (
            patch.object(readme_doctests, "DEFERRED_MEASUREMENT_MARKERS", markers),
            contextlib.redirect_stderr(io.StringIO()),
        ):
            self.assertFalse(
                readme_doctests.validate_measurement_evidence(metadata=metadata)
            )
        python_readme = workflow.REPO / "crates/rdocx-py/README.md"
        mutation = python_readme.read_text(encoding="utf-8") + "\nWheel 12 MiB\n"
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertFalse(
                readme_doctests.validate_measurement_evidence(
                    {python_readme: mutation}, metadata
                )
            )

    def test_readme_family_rejects_unbounded_superlatives(self) -> None:
        metadata = readme_doctests.cargo_metadata()
        self.assertIsNotNone(metadata)
        readmes = {
            readme_doctests.package_readme(package)
            for package in metadata["packages"]
            if isinstance(package, dict)
        }
        readmes.discard(None)
        typed_readmes = {readme for readme in readmes if isinstance(readme, Path)}
        self.assertEqual(len(typed_readmes), 27)
        self.assertTrue(readme_doctests.validate_unbounded_claims(typed_readmes))
        banned = (
            "fastest",
            "smallest",
            "lightest",
            "every library",
            "any other library",
            "all other",
            "industry-leading",
            "unmatched",
            "best-in-class",
            "faster than",
            "smaller than",
            "faster than. `rdocx` is named only in the next sentence",
        )
        for claim in banned:
            for readme in typed_readmes:
                mutation = readme.read_text(encoding="utf-8") + f"\n{claim}\n"
                with contextlib.redirect_stderr(io.StringIO()):
                    self.assertFalse(
                        readme_doctests.validate_unbounded_claims(
                            typed_readmes, {readme: mutation}
                        ),
                        f"{claim}: {readme}",
                    )
        for readme in typed_readmes:
            for comparison in (
                "Faster than `rdocx` on the named workload.",
                "Faster than release 0.13 on the named workload.",
                "Smaller than Aspose.Words on the named workload.",
            ):
                mutation = readme.read_text(encoding="utf-8") + f"\n{comparison}\n"
                self.assertTrue(
                    readme_doctests.validate_unbounded_claims(
                        typed_readmes, {readme: mutation}
                    ),
                    f"{comparison}: {readme}",
                )
        root = (workflow.REPO / "README.md").read_text(encoding="utf-8")
        self.assertIn(readme_doctests.ROOT_UNIQUENESS_CLAIM, root)

    def test_stable_release_family_has_lockstep_preparation_metadata(self) -> None:
        stable_packages = (
            "rdocx-opc",
            "rdocx-oxml",
            "rdocx-layout",
            "rdocx-html",
            "rdocx-pdf",
            "rdocx",
            "rdocx-cli",
            "rdocx-wasm",
        )

        for name in stable_packages:
            binary = os.environ.get("CARGO_RELEASE_BIN")
            command = [binary] if binary else ["cargo"]
            command.extend(
                (
                    "release",
                    "config",
                    "--manifest-path",
                    str(workflow.REPO / f"crates/{name}/Cargo.toml"),
                )
            )
            result = subprocess.run(
                command,
                check=True,
                capture_output=True,
                text=True,
            )
            release = tomllib.loads(result.stdout)
            self.assertEqual(release["shared-version"], "workspace")
            self.assertEqual(release["tag-name"], "v{{version}}")

    def test_incubating_release_family_has_lockstep_preparation_metadata(self) -> None:
        incubating_packages = (
            "oxml-core",
            "oxml-drawing",
            "oxml-layout",
            "oxml-media",
            "oxml-opc",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-layout",
            "rpptx-render",
            "rpptx-chart",
            "rpptx",
            "rpptx-cli",
        )

        for name in incubating_packages:
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            release = manifest["package"]["metadata"]["release"]
            self.assertEqual(release["shared-version"], "incubating")
            self.assertEqual(release["tag-name"], "rpptx-v{{version}}")

    def test_incubating_release_family_is_prepared_at_0_13_1(self) -> None:
        incubating_packages = (
            "oxml-core",
            "oxml-opc",
            "oxml-media",
            "oxml-layout",
            "oxml-drawing",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-render",
            "rpptx",
            "rpptx-cli",
        )
        preparation_packages = (*incubating_packages, "rpptx-wasm")
        expected_version = "0.17.1"
        root = tomllib.loads((workflow.REPO / "Cargo.toml").read_text(encoding="utf-8"))
        self.assertEqual(root["workspace"]["package"]["version"], "0.19.0")
        dependencies = root["workspace"]["dependencies"]
        lock = tomllib.loads((workflow.REPO / "Cargo.lock").read_text(encoding="utf-8"))
        lock_versions = {
            package["name"]: package["version"]
            for package in lock["package"]
            if package["name"] in preparation_packages
        }

        self.assertEqual(set(lock_versions), set(preparation_packages))
        for name in incubating_packages:
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(manifest["package"]["version"], expected_version, name)
            self.assertTrue(manifest["package"].get("description", "").strip(), name)
            self.assertTrue(manifest["package"].get("publish", True), name)
            self.assertEqual(dependencies[name]["version"], expected_version, name)
            self.assertEqual(lock_versions[name], expected_version, name)

        wasm = tomllib.loads(
            (workflow.REPO / "crates/rpptx-wasm/Cargo.toml").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual(wasm["package"]["version"], expected_version)
        self.assertFalse(wasm["package"]["publish"])
        self.assertNotIn("rpptx-wasm", dependencies)
        self.assertEqual(lock_versions["rpptx-wasm"], expected_version)

        readme_requirements = {
            "crates/oxml-core/README.md": ('oxml-core = "0.17.1"',),
            "crates/oxml-drawing/README.md": ('oxml-drawing = "0.17.1"',),
            "crates/oxml-layout/README.md": ('version = "0.17.1"',),
            "crates/oxml-media/README.md": ('oxml-media = "0.17.1"',),
            "crates/oxml-opc/README.md": ('oxml-opc = "0.17.1"',),
            "crates/oxml-pdf/README.md": (
                'oxml-pdf = "0.17.1"',
                'oxml-layout = "0.17.1"',
            ),
            "crates/oxml-chart/README.md": ('oxml-chart = "0.17.1"',),
            "crates/rpptx-chart/README.md": ('rpptx-chart = "0.17.1"',),
            "crates/rpptx-cli/README.md": ("--version '^0.17.1'",),
            "crates/rpptx-layout/README.md": ('rpptx-layout = "0.17.1"',),
            "crates/rpptx-oxml/README.md": ('rpptx-oxml = "0.17.1"',),
            "crates/rpptx-render/README.md": ('rpptx-render = "0.17.1"',),
        }
        for path, requirements in readme_requirements.items():
            text = (workflow.REPO / path).read_text(encoding="utf-8")
            for requirement in requirements:
                self.assertIn(requirement, text, path)

        source_requirements = {
            "crates/oxml-chart/src/lib.rs": (
                'manifest.contains("version = \\"0.17.1\\"")',
            ),
            "crates/oxml-drawing/src/lib.rs": (
                'manifest.contains("version = \\"0.17.1\\"")',
            ),
            "crates/rdocx-wasm/src/lib.rs": (
                'oxml-layout = { path = \\"crates/oxml-layout\\", '
                'version = \\"0.17.1\\", default-features = false }',
            ),
            "crates/rpptx-oxml/tests/integration.rs": (
                'manifest.contains("version = \\"0.17.1\\"")',
            ),
            "crates/rpptx-render/src/lib.rs": (
                'manifest.contains("version = \\"0.17.1\\"")',
            ),
            "crates/rpptx-wasm/src/lib.rs": (
                'rpptx = { path = \\"crates/rpptx\\", version = \\"0.17.1\\", '
                'default-features = false }',
            ),
            "crates/rpptx/tests/integration.rs": (
                'rpptx = { path = \\"crates/rpptx\\", version = \\"0.17.1\\", '
                'default-features = false }',
                'manifest.contains("version = \\"0.17.1\\"")',
            ),
        }
        for path, requirements in source_requirements.items():
            text = (workflow.REPO / path).read_text(encoding="utf-8")
            for requirement in requirements:
                self.assertIn(requirement, text, path)

        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assertEqual(
            ci.count(
                'verify_package "$package_root/rpptx-wasm" '
                '"@tensorbee-io/rpptx-wasm" "0.17.1" "rpptx_wasm" "rpptx-v0.17.1"'
            ),
            1,
        )

        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assert_publish_workflow_contract(publish)
        self.assertEqual(
            publish.count('unified-release-family "${{ github.ref_name }}"'),
            2,
        )

    def test_release_notes_rpptx_v0_9_0_cover_presentation_depth_boundary(
        self,
    ) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = workflow.render_release_notes(changelog, "rpptx-v0.9.0")
        normalized = " ".join(notes.split())
        for claim in (
            "collaboration",
            "timing",
            "media",
            "SmartArt",
            "ODP",
            "HTML",
            "PDF",
            "0.9.0",
        ):
            self.assertIn(claim, normalized, claim)
        self.assertIn("stable Word family remains at 0.11.1", normalized)
        self.assertNotIn("stable Word family moves", normalized)
        self.assertNotIn("github.com/tensorbee/rdocx/issues/", notes)
        self.assertNotIn("github.com/tensorbee/rdocx/pull/", notes)

    def test_release_notes_rpptx_v0_10_0_cover_selected_shared_changes(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = workflow.render_release_notes(changelog, "rpptx-v0.10.0")
        normalized = " ".join(notes.split())
        for claim in (
            "strict XML 1.0 lexical validator",
            "baseline-aware inline groups",
            "Word glossary",
            "0.10.0",
            "stable Word family remains at 0.12.0",
            "No external issue or pull request belongs to the selected family",
        ):
            self.assertIn(claim, normalized, claim)
        self.assertIn("Atul Sharma maintained the release", normalized)
        self.assertNotIn("github.com/tensorbee/rdocx/issues/", notes)
        self.assertNotIn("github.com/tensorbee/rdocx/pull/", notes)

    def test_release_notes_rpptx_v0_11_0_cover_word_package_constants(self) -> None:
        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = workflow.render_release_notes(changelog, "rpptx-v0.11.0")
        normalized = " ".join(notes.split())
        for claim in (
            "Word main content-type constants",
            "DOCX, DOCM, DOTX, and DOTM",
            "0.11.0",
            "stable Word family remains at 0.13.0",
            "No external issue or pull request belongs to the selected family",
        ):
            self.assertIn(claim, normalized, claim)
        self.assertIn("Atul Sharma maintained the release", normalized)
        self.assertNotIn("github.com/tensorbee/rdocx/issues/", notes)
        self.assertNotIn("github.com/tensorbee/rdocx/pull/", notes)

    def assert_release_preparation_metadata_contract(
        self, manifest_overrides: dict[str, str] | None = None
    ) -> None:
        manifest_overrides = manifest_overrides or {}
        root = tomllib.loads((workflow.REPO / "Cargo.toml").read_text(encoding="utf-8"))
        release = root["workspace"]["metadata"]["release"]

        self.assertTrue(release["consolidate-commits"])
        self.assertEqual(release["dependent-version"], "upgrade")
        self.assertTrue(release["verify"])
        self.assertFalse(release["publish"])
        self.assertFalse(release["tag"])
        self.assertFalse(release["push"])
        self.assertNotIn("pre-release-replacements", release)

        family_members = {"workspace": [], "incubating": []}
        manifests = {}
        for member in root["workspace"]["members"]:
            manifest_text = manifest_overrides.get(
                member,
                (workflow.REPO / member / "Cargo.toml").read_text(encoding="utf-8"),
            )
            manifest = tomllib.loads(manifest_text)
            manifests[member] = manifest
            family = manifest["package"]["metadata"]["release"]["shared-version"]
            self.assertIn(family, family_members)
            family_members[family].append(member)

        self.assertEqual(
            tuple(family_members["workspace"]),
            (
                "crates/oxml-py-support",
                "crates/rdocx-opc",
                "crates/rdocx-oxml",
                "crates/rdocx",
                "crates/rdocx-layout",
                "crates/rdocx-pdf",
                "crates/rdocx-html",
                "crates/rdocx-py",
                "crates/rdocx-cli",
                "crates/rdocx-wasm",
            ),
        )
        self.assertEqual(
            tuple(family_members["incubating"]),
            (
                "crates/oxml-core",
                "crates/oxml-drawing",
                "crates/oxml-layout",
                "crates/oxml-media",
                "crates/oxml-opc",
                "crates/oxml-pdf",
                "crates/oxml-sml",
            "crates/oxml-cli-support",
            "crates/oxml-chart",
            "crates/rpptx",
                "crates/rpptx-cli",
                "crates/rpptx-chart",
                "crates/rpptx-layout",
                "crates/rpptx-oxml",
                "crates/rpptx-render",
                "crates/rpptx-wasm",
                "crates/rpptx-py",
            ),
        )

        family_counts = {
            family: len(members) for family, members in family_members.items()
        }
        self.assertEqual(family_counts, {"workspace": 10, "incubating": 17})

        wasm_package = manifests["crates/rpptx-wasm"]["package"]
        self.assertEqual(wasm_package["name"], "rpptx-wasm")
        self.assertEqual(wasm_package["version"], "0.17.1")
        self.assertTrue(wasm_package.get("description", "").strip())
        self.assertFalse(wasm_package["publish"])
        self.assertEqual(
            wasm_package["metadata"]["release"],
            {
                "shared-version": "incubating",
                "tag-name": "rpptx-v{{version}}",
            },
        )

        dependencies = root["workspace"]["dependencies"]
        self.assertNotIn("rpptx-wasm", dependencies)
        lock = tomllib.loads((workflow.REPO / "Cargo.lock").read_text(encoding="utf-8"))
        wasm_lock_versions = tuple(
            package["version"]
            for package in lock["package"]
            if package["name"] == "rpptx-wasm"
        )
        self.assertEqual(wasm_lock_versions, ("0.17.1",))

    def test_release_preparation_metadata_cannot_mutate_external_state(self) -> None:
        self.assert_release_preparation_metadata_contract()

    def test_release_preparation_metadata_rejects_a_wasm_family_mutation(
        self,
    ) -> None:
        member = "crates/rpptx-wasm"
        manifest = (workflow.REPO / member / "Cargo.toml").read_text(
            encoding="utf-8"
        )
        mutated = manifest.replace(
            'shared-version = "incubating"',
            'shared-version = "workspace"',
            1,
        )
        self.assertNotEqual(mutated, manifest)
        with self.assertRaises(AssertionError):
            self.assert_release_preparation_metadata_contract({member: mutated})

    def test_release_preparation_metadata_rejects_wasm_tag_and_version_mutations(
        self,
    ) -> None:
        member = "crates/rpptx-wasm"
        manifest = (workflow.REPO / member / "Cargo.toml").read_text(
            encoding="utf-8"
        )
        mutations = {
            "stable-tag-template": manifest.replace(
                'tag-name = "rpptx-v{{version}}"',
                'tag-name = "v{{version}}"',
                1,
            ),
            "workspace-version": manifest.replace(
                'version = "0.17.1"',
                "version.workspace = true",
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, manifest, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_release_preparation_metadata_contract({member: mutated})

    def assert_partial_v0_11_0_cleanup_contract(self, plan: str) -> None:
        approach = plan[
            plan.index("## Approach") : plan.index("## Rejected alternatives")
        ]
        normalized = " ".join(approach.split())
        bash_blocks = re.findall(r"```bash\n(.*?)```", plan, flags=re.DOTALL)
        self.assertEqual(len(bash_blocks), 1)
        fenced_commands = tuple(
            line.strip() for line in bash_blocks[0].splitlines() if line.strip()
        )
        authorized_commands = (
            "cargo yank --registry crates-io --version 0.11.0 rdocx-opc",
            "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml",
        )
        self.assertEqual(fenced_commands, authorized_commands)

        authorized_block = (
            "```bash\n" + "\n".join(authorized_commands) + "\n```"
        )
        self.assertEqual(plan.count(authorized_block), 1)
        plan_without_authorized_commands = plan.replace(authorized_block, "", 1)
        command_token = re.compile(
            r"\b(?:env|command|sudo|cargo|git|gh|curl|wget|python|python3|npm|"
            r"npx|bash|sh|zsh)\s+"
        )
        self.assertNotRegex(plan_without_authorized_commands, command_token)
        for contract in (
            "Complete coherent stable releases remain available.",
            "separate final approval immediately before the first yank",
            "No other external mutation is authorized.",
            "Do not delete or move tags, create a release, post comments, close external issues or pull requests, or alter any other version.",
        ):
            self.assertIn(contract, normalized)

    def test_partial_v0_11_0_cleanup_contract(self) -> None:
        plan = (workflow.REPO / ".claude/plans/F-X070-design.md").read_text(
            encoding="utf-8"
        )
        self.assert_partial_v0_11_0_cleanup_contract(plan)
        self.assertEqual(plan.count("`docs/hld/11-migration-plan.md`"), 2)

        migration = (
            workflow.REPO / "docs/hld/11-migration-plan.md"
        ).read_text(encoding="utf-8")
        normalized_migration = " ".join(migration.split())
        self.assertIn("Do not yank a complete coherent release.", migration)
        self.assertIn(
            "Both incomplete 0.11.0 entries are yanked after the complete "
            "0.11.1 family verified and a separate immediate approval was granted.",
            normalized_migration,
        )
        self.assertIn(
            "The complete seven-package rdocx family is published at stable "
            "0.11.1",
            normalized_migration,
        )
        self.assertIn(
            "The complete 15-package shared and PowerPoint family is published "
            "at 0.8.0",
            normalized_migration,
        )
        self.assertIn(
            "The immutable 0.6.0 stable and 0.1.3 shared family releases remain "
            "available as historical boundaries.",
            normalized_migration,
        )
        self.assertIn(
            "Normal local sprint ledgers, progress notes, review artifacts, and "
            "handoff records still advance through the feature workflow.",
            normalized_migration,
        )
        self.assertIn(
            "Both incomplete 0.11.0 entries are yanked after the complete "
            "0.11.1 family verified and a separate immediate approval was granted.",
            normalized_migration,
        )

        backlog = (
            workflow.REPO / "docs/hld/14-development-backlog.md"
        ).read_text(encoding="utf-8")
        normalized_backlog = " ".join(backlog.split())
        local_record_contract = (
            "Normal local sprint ledgers, progress notes, review artifacts, and "
            "handoff records still advance through the feature workflow."
        )
        self.assertIn(local_record_contract, normalized_backlog)
        self.assertIn(local_record_contract, " ".join(plan.split()))

        normalized_plan = " ".join(plan.split())
        for evidence in (
            "`rdocx-opc@0.11.0` and `rdocx-oxml@0.11.0` read back with "
            "`yanked=true`",
            "all seven 0.11.1 packages read back with `yanked=false` under sole "
            "owner `mantissaman (Atul Sharma)`",
            "the other five 0.11.0 package endpoints return 404",
            "The remote annotated `v0.11.0` tag still peels to "
            "`25350d000ed7ed96bf4f6e371f01f8fbc8e2cec4`",
            "the v0.11.0 GitHub release lookup returns 404",
        ):
            self.assertIn(evidence, normalized_plan)
        for completed_item in (
            "- [x] Stop for separate final approval immediately before the first yank.",
            "- [x] Yank exactly `rdocx-opc@0.11.0` and `rdocx-oxml@0.11.0`.",
            "- [x] Verify yanked flags, complete live 0.11.1 family, immutable tag, and absent v0.11.0 release.",
        ):
            self.assertIn(completed_item, plan)
        self.assertIn(
            "- [x] Complete the delivery records without any unrelated external mutation.",
            plan,
        )

        mutations = {
            "missing-package": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "",
                1,
            ),
            "other-version": plan.replace(
                "--version 0.11.0 rdocx-opc",
                "--version 0.11.1 rdocx-opc",
                1,
            ),
            "extra-package": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "cargo yank --registry crates-io --version 0.11.0 rdocx-layout\n",
                1,
            ),
            "tag-deletion": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "git push origin --delete refs/tags/v0.11.0\n",
                1,
            ),
            "github-release-creation": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "gh release create v0.11.0\n",
                1,
            ),
            "issue-closure": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "gh issue close 53\n",
                1,
            ),
            "pr-closure": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "gh pr close 54\n",
                1,
            ),
            "unrelated-registry-mutation": plan.replace(
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n",
                "cargo yank --registry crates-io --version 0.11.0 rdocx-oxml\n"
                "cargo publish --registry crates-io -p rdocx\n",
                1,
            ),
            "out-of-block-mutation": plan.replace(
                "```\n\nNo other external mutation is authorized.",
                "```\ncargo publish --registry crates-io -p rdocx\n\n"
                "No other external mutation is authorized.",
                1,
            ),
            "outside-approach-release": plan.replace(
                "## Rejected alternatives\n",
                "## Rejected alternatives\n\ngh release create v0.11.0\n",
                1,
            ),
            "env-prefixed-release": plan.replace(
                "```\n\nNo other external mutation is authorized.",
                "```\nenv gh release create v0.11.0\n\n"
                "No other external mutation is authorized.",
                1,
            ),
            "env-prefixed-tag-deletion": plan.replace(
                "```\n\nNo other external mutation is authorized.",
                "```\nenv git push origin --delete refs/tags/v0.11.0\n\n"
                "No other external mutation is authorized.",
                1,
            ),
            "env-prefixed-registry-mutation": plan.replace(
                "```\n\nNo other external mutation is authorized.",
                "```\nenv cargo publish --registry crates-io -p rdocx\n\n"
                "No other external mutation is authorized.",
                1,
            ),
            "shell-wrapped-pr-closure": plan.replace(
                "```\n\nNo other external mutation is authorized.",
                "```\ncommand sh -c 'gh pr close 54'\n\n"
                "No other external mutation is authorized.",
                1,
            ),
            "missing-immediate-approval": plan.replace(
                "separate final approval immediately before the first yank",
                "general sprint approval",
                1,
            ),
            "release-mutation": plan.replace(
                "No other external mutation is authorized.",
                "Create a release after the cleanup.",
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, plan, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_partial_v0_11_0_cleanup_contract(mutated)

    def test_python_release_contract_keeps_distribution_versions_independent(
        self,
    ) -> None:
        expected = {
            "rdocx": ("rdocx-py", "0.19.0", "v0.19.0"),
            "rpptx": ("rpptx-py", "0.17.1", "rpptx-v0.17.1"),
        }
        workspace = tomllib.loads(
            (workflow.REPO / "Cargo.toml").read_text(encoding="utf-8")
        )
        lock = tomllib.loads(
            (workflow.REPO / "Cargo.lock").read_text(encoding="utf-8")
        )
        for distribution, (crate, version, tag) in expected.items():
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{crate}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            project = tomllib.loads(
                (workflow.REPO / f"crates/{crate}/pyproject.toml").read_text(
                    encoding="utf-8"
                )
            )
            native = tomllib.loads(
                (workflow.REPO / f"crates/{distribution}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            crate_version = manifest["package"]["version"]
            if crate_version == {"workspace": True}:
                crate_version = workspace["workspace"]["package"]["version"]
            native_version = native["package"]["version"]
            if native_version == {"workspace": True}:
                native_version = workspace["workspace"]["package"]["version"]
            self.assertEqual(crate_version, version)
            self.assertEqual(native_version, version)
            self.assertEqual(
                workspace["workspace"]["dependencies"][crate]["version"],
                version,
            )
            self.assertEqual(
                [
                    package["version"]
                    for package in lock["package"]
                    if package["name"] == crate
                ],
                [version],
            )
            self.assertEqual(project["project"]["name"], distribution)
            self.assertEqual(project["project"]["version"], version)
            match = workflow.PYTHON_RELEASE_TAG_RE.fullmatch(tag)
            self.assertIsNotNone(match)
            assert match is not None
            selected = match.group("legacy") or (
                "rdocx" if match.group("stable") else "rpptx"
            )
            self.assertEqual(selected, distribution)
            self.assertEqual(match.group("version"), version)

    def test_python_release_contract_requires_complete_project_metadata(
        self,
    ) -> None:
        expected = {
            "rdocx": {
                "crate": "rdocx-py",
                "summary": (
                    "Native DOCX creation, editing, comparison, layout, and "
                    "rendering for Python"
                ),
                "keywords": ["docx", "word", "ooxml", "documents", "pdf"],
            },
            "rpptx": {
                "crate": "rpptx-py",
                "summary": (
                    "Native PPTX creation, editing, comments, notes, and "
                    "rendering for Python"
                ),
                "keywords": [
                    "pptx",
                    "powerpoint",
                    "ooxml",
                    "presentations",
                    "pdf",
                ],
            },
        }
        classifiers = {
            "Development Status :: 4 - Beta",
            "Intended Audience :: Developers",
            "Programming Language :: Python :: 3",
            "Programming Language :: Python :: 3 :: Only",
            "Programming Language :: Python :: Implementation :: CPython",
            "Programming Language :: Rust",
            "Topic :: Office/Business",
            "Topic :: Software Development :: Libraries",
        }
        project_urls = {
            "Homepage": "https://github.com/tensorbee/rdocx",
            "Repository": "https://github.com/tensorbee/rdocx",
            "Issues": "https://github.com/tensorbee/rdocx/issues",
            "Changelog": "https://github.com/tensorbee/rdocx/blob/main/CHANGELOG.md",
        }

        for distribution, contract in expected.items():
            crate = contract["crate"]
            package_dir = workflow.REPO / "crates" / crate
            metadata = tomllib.loads(
                (package_dir / "pyproject.toml").read_text(encoding="utf-8")
            )["project"]
            manifest = tomllib.loads(
                (package_dir / "Cargo.toml").read_text(encoding="utf-8")
            )
            readme = (package_dir / "README.md").read_text(encoding="utf-8")

            self.assertEqual(metadata["description"], contract["summary"])
            self.assertEqual(metadata["dynamic"], ["readme"])
            self.assertEqual(manifest["package"]["readme"], "README.md")
            self.assertEqual(metadata["authors"], [{"name": "Atul Sharma"}])
            self.assertEqual(metadata["keywords"], contract["keywords"])
            self.assertEqual(set(metadata["classifiers"]), classifiers)
            self.assertEqual(metadata["urls"], project_urls)
            self.assertIn(f"# {distribution}-py", readme)
            self.assertIn("## Installation", readme)
            self.assertIn(f"python -m pip install {distribution}", readme)
            self.assertIn("## Quick start", readme)
            self.assertIn("## Type checking", readme)
            self.assertIn("## Project links", readme)

    def test_rdocx_v0_15_0_unified_family_contract(self) -> None:
        family = workflow.validate_unified_release_family("v0.19.0")
        self.assertEqual(family["distribution"], "rdocx")
        self.assertEqual(family["version"], "0.19.0")
        self.assertEqual(
            set(workflow.RELEASE_CRATES["rdocx"]),
            {
                "rdocx-opc", "rdocx-oxml", "rdocx-layout", "rdocx-html",
                "rdocx-pdf", "rdocx", "rdocx-cli",
            },
        )
        project = tomllib.loads(
            (workflow.REPO / "crates/rdocx-py/pyproject.toml").read_text()
        )
        self.assertEqual(project["project"]["version"], "0.19.0")

    def test_unified_release_family_rejects_mismatched_version_carriers(self) -> None:
        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        stable = workspace["workspace"]["package"]["version"]
        incubating = tomllib.loads(
            (workflow.REPO / "crates/rpptx/Cargo.toml").read_text()
        )["package"]["version"]
        self.assertEqual(
            workflow.validate_unified_release_family(f"v{stable}")["distribution"],
            "rdocx",
        )
        self.assertEqual(
            workflow.validate_unified_release_family(f"rpptx-v{incubating}")["distribution"],
            "rpptx",
        )
        with self.assertRaises(ValueError):
            workflow.validate_unified_release_family(f"py-rdocx-v{stable}")
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "Cargo.toml").write_bytes((workflow.REPO / "Cargo.toml").read_bytes())
            (root / "Cargo.lock").write_bytes((workflow.REPO / "Cargo.lock").read_bytes())
            for member in workspace["workspace"]["members"]:
                crate = Path(member).name
                destination = root / "crates" / crate
                destination.mkdir(parents=True)
                (destination / "Cargo.toml").write_bytes(
                    (workflow.REPO / "crates" / crate / "Cargo.toml").read_bytes()
                )
            project = root / "crates" / "rdocx-py" / "pyproject.toml"
            project.write_bytes(
                (workflow.REPO / "crates" / "rdocx-py" / "pyproject.toml").read_bytes()
            )
            original_project = project.read_bytes()
            original_manifest = (root / "crates" / "rdocx" / "Cargo.toml").read_bytes()
            with patch.object(workflow, "REPO", root):
                self.assertEqual(
                    workflow.validate_unified_release_family(f"v{stable}")["version"],
                    stable,
                )
                project.write_text(
                    project.read_text().replace(
                        f'version = "{stable}"', 'version = "99.0.0"', 1
                    )
                )
                with self.assertRaisesRegex(ValueError, "Python distribution differs"):
                    workflow.validate_unified_release_family(f"v{stable}")
                project.write_bytes(original_project)
                manifest = root / "crates" / "rdocx" / "Cargo.toml"
                manifest.write_text(manifest.read_text().replace(
                    '[package]', '[package]\npublish = false', 1
                ))
                with self.assertRaisesRegex(ValueError, "selected publishable crates differ"):
                    workflow.validate_unified_release_family(f"v{stable}")
                manifest.write_bytes(original_manifest)
                lock = root / "Cargo.lock"
                original_lock = lock.read_bytes()
                lock.write_text(lock.read_text().replace(
                    f'name = "rdocx"\nversion = "{stable}"',
                    'name = "rdocx"\nversion = "99.0.0"', 1
                ))
                with self.assertRaisesRegex(ValueError, "Cargo.lock lacks rdocx"):
                    workflow.validate_unified_release_family(f"v{stable}")
                lock.write_bytes(original_lock)

                # Mutate rdocx-wasm version, Cargo.lock entry, and publish = false
                wasm_manifest = root / "crates" / "rdocx-wasm" / "Cargo.toml"
                original_wasm = wasm_manifest.read_bytes()
                wasm_manifest.write_text(
                    wasm_manifest.read_text().replace("version.workspace = true", 'version = "99.0.0"', 1)
                )
                with self.assertRaisesRegex(ValueError, "rdocx-wasm is 99.0.0"):
                    workflow.validate_unified_release_family(f"v{stable}")
                wasm_manifest.write_bytes(original_wasm)
                wasm_manifest.write_text(
                    wasm_manifest.read_text().replace("publish = false", "publish = true", 1)
                )
                with self.assertRaisesRegex(ValueError, "selected publishable crates differ"):
                    workflow.validate_unified_release_family(f"v{stable}")
                wasm_manifest.write_bytes(original_wasm)
                lock.write_text(lock.read_text().replace(
                    f'name = "rdocx-wasm"\nversion = "{stable}"',
                    'name = "rdocx-wasm"\nversion = "99.0.0"', 1
                ))
                with self.assertRaisesRegex(ValueError, "Cargo.lock lacks rdocx-wasm"):
                    workflow.validate_unified_release_family(f"v{stable}")
                lock.write_bytes(original_lock)

    def test_rpptx_v0_13_1_unified_family_contract(self) -> None:
        family = workflow.validate_unified_release_family("rpptx-v0.17.1")
        self.assertEqual(family["distribution"], "rpptx")
        self.assertEqual(family["version"], "0.17.1")
        self.assertEqual(len(workflow.RELEASE_CRATES["rpptx"]), 15)
        self.assertTrue(set(workflow.RELEASE_CRATES["rpptx"]).isdisjoint(
            workflow.RELEASE_CRATES["rdocx"]
        ))
        # This historical rendered body and its contribution inventory stay immutable.
        notes = workflow.render_release_notes(
            (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8"),
            "rpptx-v0.13.1",
        )
        for heading in ("Highlights", "Added", "Fixed", "Compatibility", "Contributors"):
            self.assertIn(f"### {heading}\n", notes)
        self.assertEqual(
            {int(number) for number in re.findall(r"rdocx/issues/(\d+)", notes)},
            {266},
        )
        self.assertEqual(
            {int(number) for number in re.findall(r"rdocx/pull/(\d+)", notes)},
            {173, 175, 181, 188, 189, 192, 196, 206, 207, 208, 209,
             218, 219, 221, 222, 223, 224, 230, 231, 234, 235, 238, 242, 252},
        )
        self.assertIn("[@hadim](https://github.com/hadim)", notes)
        self.assertIn("`oxml-layout::LineBreakParams` gained required public fields", notes)
        self.assertIn("six `cp39-abi3` wheels", notes)
        self.assertIn("`SHA256SUMS`", notes)

    def test_published_unified_release_requires_exact_registry_files(self) -> None:
        import base64
        from hashlib import sha256, sha512
        from urllib.response import addinfourl
        from urllib.request import Request

        workspace = tomllib.loads((workflow.REPO / "Cargo.toml").read_text())
        version = workspace["workspace"]["package"]["version"]
        with tempfile.TemporaryDirectory() as directory:
            assets = Path(directory)
            expected = {}
            for platform in workflow.PYTHON_RELEASE_PLATFORMS:
                name = f"rdocx-{version}-cp39-abi3-{platform}.whl"
                payload = name.encode()
                (assets / name).write_bytes(payload)
                expected[name] = sha256(payload).hexdigest()
            name = f"rdocx-{version}.tar.gz"
            (assets / name).write_bytes(name.encode())
            expected[name] = sha256(name.encode()).hexdigest()
            npm_name = f"tensorbee-io-rdocx-wasm-{version}.tgz"
            npm_bytes = npm_name.encode()
            (assets / npm_name).write_bytes(npm_bytes)
            npm_integrity = [
                "sha512-" + base64.b64encode(sha512(npm_bytes).digest()).decode("ascii")
            ]

            clock = [0.0]
            requests = []
            def registry_response(request: Request) -> object:
                self.assertEqual(request.timeout, 30)
                requests.append((request.full_url, clock[0]))
                if "pypi.org" in request.full_url:
                    result = {"urls": [
                        {"filename": filename, "digests": {"sha256": digest}}
                        for filename, digest in expected.items()
                    ]}
                elif "registry.npmjs.org" in request.full_url:
                    self.assertEqual(
                        request.full_url,
                        "https://registry.npmjs.org/@tensorbee-io%2Frdocx-wasm",
                    )
                    result = {
                        "versions": {
                            version: {
                                "version": version,
                                "dist": {"integrity": npm_integrity[0]},
                            }
                        }
                    }
                else:
                    result = {"version": {"num": version}}
                redirect = 'crates.io' in request.full_url and '?' not in request.full_url
                response = addinfourl(io.BytesIO(json.dumps(result).encode()),
                                      {'location': request.full_url+'?redirected=1'} if redirect else {},
                                      request.full_url, 302 if redirect else 200)
                response.msg = 'synthetic registry response'
                return response

            class Transport(workflow.urllib.request.HTTPSHandler):
                def https_open(self, request):
                    return registry_response(request)

            build = workflow.urllib.request.build_opener
            def make_opener(*handlers):
                return build(*handlers, Transport())

            with patch.object(workflow.urllib.request, "build_opener", side_effect=make_opener), \
                    patch.object(workflow.time, 'sleep', side_effect=lambda seconds: clock.__setitem__(0, clock[0]+seconds)):
                result = workflow.verify_published_unified_release(f"v{version}", assets)
            self.assertEqual(result["distribution"], "rdocx")
            starts = [at for url, at in requests if 'crates.io' in url]
            self.assertEqual(len(starts), 2*len(workflow.RELEASE_CRATES['rdocx']))
            self.assertTrue(all(b-a >= 1 for a, b in zip(starts, starts[1:])), requests)
            expected[name] = "0" * 64
            with patch.object(workflow.urllib.request, "build_opener", side_effect=make_opener):
                with patch.object(workflow.time, "sleep", return_value=None):
                    with self.assertRaisesRegex(ValueError, "PyPI exact files=False"):
                        workflow.verify_published_unified_release(f"v{version}", assets)
            expected[name] = sha256(name.encode()).hexdigest()
            npm_integrity[0] = "sha512-corrupted"
            with patch.object(workflow.urllib.request, "build_opener", side_effect=make_opener):
                with patch.object(workflow.time, "sleep", return_value=None):
                    with self.assertRaisesRegex(ValueError, "npm exact tarball=False"):
                        workflow.verify_published_unified_release(f"v{version}", assets)

    @staticmethod
    def npm_test_declarations(exports: dict[str, tuple[str, ...]]) -> str:
        declarations = []
        for name, members in exports.items():
            signatures = [
                f"  {member}: string;"
                if member.startswith("readonly ")
                else f"  {member}(): void;"
                for member in members
            ]
            declarations.extend([f"export class {name} {{", "  free(): void;", *signatures, "}"])
        return "\n".join(declarations) + "\n"

    def test_npm_picture_exports_resolve_on_their_own_classes(self) -> None:
        spec = workflow.NPM_RELEASE_METADATA["rdocx"]
        expected = spec["exports"]
        declarations = self.npm_test_declarations(expected)
        workflow.validate_wasm_declarations(spec["package"], declarations, expected)
        without_line_fill = {**expected, "WasmPictureLine": ("constructor",)}
        with self.assertRaisesRegex(ValueError, r"WasmPictureLine missing=\['setFill'\]"):
            workflow.validate_wasm_declarations(
                spec["package"], self.npm_test_declarations(without_line_fill), expected
            )

    def test_npm_drawing_exports_resolve_on_their_own_classes(self) -> None:
        spec = workflow.NPM_RELEASE_METADATA["rdocx"]
        expected = spec["exports"]
        workflow.validate_wasm_declarations(
            spec["package"], self.npm_test_declarations(expected), expected
        )
        moved = {**expected}
        moved["WasmDrawingPayload"] = tuple(
            method for method in moved["WasmDrawingPayload"] if method != "addChild"
        )
        moved["WasmDrawingOptions"] += ("addChild",)
        with self.assertRaisesRegex(ValueError, r"WasmDrawingPayload missing=\['addChild'\]"):
            workflow.validate_wasm_declarations(
                spec["package"], self.npm_test_declarations(moved), expected
            )

    def test_stage_and_validate_npm_release_artifacts(self) -> None:
        for distribution, version, tag in (
            ("rdocx", "0.19.0", "v0.19.0"),
            ("rpptx", "0.17.1", "rpptx-v0.17.1"),
        ):
            spec = workflow.NPM_RELEASE_METADATA[distribution]
            stem = str(spec["stem"])
            with self.subTest(distribution=distribution), tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                pkg = root / "pkg"
                dist = root / "dist"
                pkg.mkdir()
                dist.mkdir()
                (pkg / "package.json").write_text(
                    json.dumps({"name": spec["package"], "version": version}),
                    encoding="utf-8",
                )
                (pkg / f"{stem}.js").write_text("export function initSync() {}\n", encoding="utf-8")
                declarations = self.npm_test_declarations(spec["exports"])
                (pkg / f"{stem}.d.ts").write_text(
                    declarations,
                    encoding="utf-8",
                )
                (pkg / f"{stem}_bg.wasm").write_bytes(b"\x00asm\x01\x00\x00\x00")
                (pkg / f"{stem}_bg.wasm.d.ts").write_text("export const memory: WebAssembly.Memory;\n", encoding="utf-8")
                (pkg / ".gitignore").write_text("*\n", encoding="utf-8")

                staged = workflow.stage_npm_package(distribution, pkg)
                self.assertEqual(staged["package"], spec["package"])
                self.assertFalse((pkg / ".gitignore").exists())
                self.assertTrue((pkg / "node.mjs").is_file())
                node_wrapper = (pkg / "node.mjs").read_text(encoding="utf-8")
                self.assertIn("const wasm = initSync({ module: wasmBytes });", node_wrapper)
                self.assertIn("export default async function init() {\n  return wasm;\n}", node_wrapper)

                tarball = dist / f"tensorbee-io-{distribution}-wasm-{version}.tgz"

                def pack_from(folder: Path, out: Path, extra_entries: list[tuple[str, bytes]] = ()) -> None:
                    with tarfile.open(out, "w:gz") as archive:
                        for path in sorted(folder.iterdir()):
                            if path.is_file():
                                archive.add(path, arcname=f"package/{path.name}")
                        for name, payload in extra_entries:
                            info = tarfile.TarInfo(name)
                            info.size = len(payload)
                            archive.addfile(info, io.BytesIO(payload))

                pack_from(pkg, tarball)
                validated = workflow.validate_npm_release_artifacts(tag, dist)
                self.assertEqual(validated["package"], spec["package"])
                self.assertEqual(validated["version"], version)

                # Bad WASM magic header rejected
                (pkg / f"{stem}_bg.wasm").write_bytes(b"not-wasm")
                pack_from(pkg, tarball)
                with self.assertRaisesRegex(ValueError, "WASM magic header"):
                    workflow.validate_npm_release_artifacts(tag, dist)
                (pkg / f"{stem}_bg.wasm").write_bytes(b"\x00asm\x01\x00\x00\x00")

                # Missing export rejected
                (pkg / f"{stem}.d.ts").write_text("export class WasmApi {\n  free(): void;\n}\n", encoding="utf-8")
                pack_from(pkg, tarball)
                with self.assertRaisesRegex(ValueError, "TypeScript exports differ"):
                    workflow.validate_npm_release_artifacts(tag, dist)
                (pkg / f"{stem}.d.ts").write_text(
                    declarations,
                    encoding="utf-8",
                )

                # Path traversal rejected
                pack_from(pkg, tarball, [("../escape.txt", b"bad")])
                with self.assertRaisesRegex(ValueError, "outside package/"):
                    workflow.validate_npm_release_artifacts(tag, dist)

                # Duplicate member rejected
                pack_from(pkg, tarball, [("package/node.mjs", b"dup")])
                with self.assertRaisesRegex(ValueError, "duplicate tar members"):
                    workflow.validate_npm_release_artifacts(tag, dist)

                # Symlink and hardlink members rejected
                for link_type in (tarfile.SYMTYPE, tarfile.LNKTYPE):
                    with tarfile.open(tarball, "w:gz") as archive:
                        for path in sorted(pkg.iterdir()):
                            if path.is_file() and path.name != "node.mjs":
                                archive.add(path, arcname=f"package/{path.name}")
                        link_info = tarfile.TarInfo("package/node.mjs")
                        link_info.type = link_type
                        link_info.linkname = f"{stem}.js"
                        archive.addfile(link_info)
                    with self.assertRaisesRegex(ValueError, "not a regular file"):
                        workflow.validate_npm_release_artifacts(tag, dist)

                # Non-object JSON in package.json rejected in both stage and validate
                orig_pkg_json = (pkg / "package.json").read_bytes()
                (pkg / "package.json").write_text("[]\n", encoding="utf-8")
                with self.assertRaisesRegex(ValueError, "must contain a JSON object"):
                    workflow.stage_npm_package(distribution, pkg)
                pack_from(pkg, tarball)
                with self.assertRaisesRegex(ValueError, "must be a JSON object"):
                    workflow.validate_npm_release_artifacts(tag, dist)
                (pkg / "package.json").write_bytes(orig_pkg_json)

                # Non-UTF-8 payloads rejected
                for bad_name in ("package.json", "README.md", "LICENSE", "node.mjs", f"{stem}.d.ts"):
                    saved_bytes = (pkg / bad_name).read_bytes()
                    (pkg / bad_name).write_bytes(b"\xff\xfe\xfd")
                    pack_from(pkg, tarball)
                    with self.assertRaises(UnicodeDecodeError):
                        workflow.validate_npm_release_artifacts(tag, dist)
                    (pkg / bad_name).write_bytes(saved_bytes)

                # Manifest contract mutations rejected
                base_manifest = json.loads(orig_pkg_json.decode("utf-8"))
                manifest_mutations = [
                    ({"name": "@wrong/pkg"}, "name is"),
                    ({"version": "9.9.9"}, "version is"),
                    ({"type": "commonjs"}, "type must be"),
                    ({"license": "MIT"}, "license is"),
                    ({"types": "./wrong.d.ts"}, "types is"),
                    ({"publishConfig": {"access": "public", "provenance": False}}, "provenance publishConfig"),
                    ({"exports": {".": {"node": {"import": "./node.mjs"}, "default": {"import": f"./{stem}.js"}}}}, "universal node/default/wasm exports"),
                    ({"repository": {"type": "git", "url": "git+https://github.com/tensorbee/rdocx.git", "directory": "crates/wrong"}}, "repository metadata differs"),
                ]
                for patch_fields, pattern in manifest_mutations:
                    mutated_manifest = {**base_manifest, **patch_fields}
                    (pkg / "package.json").write_text(json.dumps(mutated_manifest), encoding="utf-8")
                    pack_from(pkg, tarball)
                    with self.assertRaisesRegex(ValueError, pattern):
                        workflow.validate_npm_release_artifacts(tag, dist)
                (pkg / "package.json").write_bytes(orig_pkg_json)

                # Additive TypeScript export drift rejected
                (pkg / f"{stem}.d.ts").write_text(
                    declarations.replace("  free(): void;", "  free(): void;\n  extraMethod(): void;", 1),
                    encoding="utf-8",
                )
                pack_from(pkg, tarball)
                with self.assertRaisesRegex(ValueError, "TypeScript exports differ"):
                    workflow.validate_npm_release_artifacts(tag, dist)
                (pkg / f"{stem}.d.ts").write_text(
                    declarations,
                    encoding="utf-8",
                )

                # Tampered node.mjs, README.md, and LICENSE rejected
                for tampered, pattern in (
                    ("node.mjs", "node.mjs does not match"),
                    ("README.md", "README.md does not match"),
                    ("LICENSE", "LICENSE does not match"),
                ):
                    saved_bytes = (pkg / tampered).read_bytes()
                    (pkg / tampered).write_text("tampered\n", encoding="utf-8")
                    pack_from(pkg, tarball)
                    with self.assertRaisesRegex(ValueError, pattern):
                        workflow.validate_npm_release_artifacts(tag, dist)
                    (pkg / tampered).write_bytes(saved_bytes)

                # Restore clean tarball, then test directory checks and legacy tag rejection
                pack_from(pkg, tarball)
                stray_dir = dist / "stray"
                stray_dir.mkdir()
                with self.assertRaisesRegex(ValueError, "non-regular entry"):
                    workflow.validate_npm_release_artifacts(tag, dist)
                stray_dir.rmdir()
                with self.assertRaisesRegex(ValueError, "not a unified release tag"):
                    workflow.validate_npm_release_artifacts(f"py-{distribution}-v{version}", dist)
                with self.assertRaisesRegex(ValueError, "is not a directory"):
                    workflow.validate_npm_release_artifacts(tag, root / "missing-dir")

    def test_unified_release_contract_requires_complete_attested_family(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        self.assertFalse((workflow.REPO / ".github/workflows/publish.yml").exists())
        self.assertIn('tags: ["v*", "rpptx-v*"]', wheels)
        self.assertIn("  build-cli-assets:", wheels)
        self.assertIn("  build-wheels:", wheels)
        self.assertIn("  build-sdists:", wheels)
        self.assertIn("  build-wasm-npm:", wheels)
        self.assertIn("  release-assets:", wheels)
        self.assertIn("  publish-crates:", wheels)
        self.assertIn("  publish-pypi:", wheels)
        self.assertIn("  publish-npm:", wheels)
        self.assertIn("  release:", wheels)
        self.assert_wheels_workflow_contract(wheels.encode())
        self.assertIn("gh attestation verify", wheels)
        self.assertIn("SHA256SUMS", wheels)
        self.assertIn("actions/attest-build-provenance@", wheels)
        self.assertIn("needs: [publish-crates, publish-pypi, publish-npm, release-assets]", wheels)

    def test_release_package_inventory_uses_unpacked_dry_run_packages(self) -> None:
        for distribution in ("rpptx", "rdocx"):
            project = tomllib.loads((
                workflow.REPO / "crates" / f"{distribution}-py" / "pyproject.toml"
            ).read_text())
            version = project["project"]["version"]
            tag = f"{'rpptx-' if distribution == 'rpptx' else ''}v{version}"
            with self.subTest(distribution=distribution), tempfile.TemporaryDirectory() as directory:
                package_dir = Path(directory)
                names = [
                    f"{crate}-{version}"
                    for crate in workflow.RELEASE_CRATES[distribution]
                ]
                for name in names:
                    package = package_dir / name
                    package.mkdir()
                    (package / "Cargo.toml").write_text("[package]\n")
                workflow.validate_release_package_inventory(tag, package_dir)
                missing = package_dir / names[0]
                missing.rename(package_dir / "removed")
                with self.assertRaisesRegex(ValueError, "missing="):
                    workflow.validate_release_package_inventory(tag, package_dir)
                (package_dir / "removed").rename(missing)
                extra = package_dir / f"unexpected-{version}"
                extra.mkdir()
                with self.assertRaisesRegex(ValueError, "extra="):
                    workflow.validate_release_package_inventory(tag, package_dir)
                extra.rmdir()
                (missing / "Cargo.toml").unlink()
                with self.assertRaisesRegex(ValueError, "incomplete"):
                    workflow.validate_release_package_inventory(tag, package_dir)

    def test_manual_wheel_dispatch_is_build_only(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        self.assertIn("workflow_dispatch:", wheels)
        for job in ("publish-crates", "publish-pypi", "publish-npm", "release"):
            block = self.yaml_block(wheels, f"  {job}:")
            self.assertIn("github.event_name == 'push'", block.split("    steps:", 1)[0])

    def test_python_release_contract_rejects_partial_or_unapproved_publication(
        self,
    ) -> None:
        release = (workflow.REPO / ".claude/commands/release.md").read_text()
        notes = (workflow.REPO / ".claude/commands/release-notes.md").read_text()
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        self.assertIn("# /release {vX.Y.Z | rpptx-vX.Y.Z}", release)
        self.assertIn("# /release-notes {vX.Y.Z | rpptx-vX.Y.Z}", notes)
        self.assertIn("exact `main` merge", release)
        self.assertIn("separate explicit go or no-go", release)
        self.assertIn("retain the immutable tag", release)
        self.assertIn("do not create a GitHub release", release)
        self.assertIn("environment: pypi", wheels)
        self.assertIn("environment: npm", wheels)
        self.assertIn("needs: [publish-crates, publish-pypi, publish-npm, release-assets]", wheels)
        self.assertNotIn('tags: ["py-rdocx-v*", "py-rpptx-v*"]', wheels)
        for before, after in (
            ("separate explicit go or no-go", "prior approval"),
            ("exact `main` merge", "sprint branch"),
            ("retain the immutable tag", "move the tag"),
        ):
            with self.subTest(before=before):
                self.assertIn(before, release)
                self.assertNotIn(before, release.replace(before, after, 1))

    def test_release_command_is_the_only_release_tag_authority(self) -> None:
        release = (workflow.REPO / ".claude/commands/release.md").read_text()
        close = (workflow.REPO / ".claude/commands/close-sprint.md").read_text()
        run = (workflow.REPO / ".claude/commands/run-sprint.md").read_text()
        self.assertIn("This command alone may", release)
        self.assertIn("create or push a release tag or start crates.io, PyPI, and npm publication", release)
        self.assertIn("clean `main`", release)
        self.assertIn("same SHA as `origin/main`", release)
        self.assertIn("Consume the closed sprint's authenticated full verification", release)
        self.assertIn("A latest failed full attempt blocks reuse of an older green one", release)
        self.assertIn("Fresh registry, publisher and approval checks remain due", release)
        self.assertIn("separate explicit go or no-go immediately before the first external", release)
        self.assertIn("A prepared release follows through `/release`", close)
        self.assertIn("Do not create or push a release tag", run)
        self.assertIn("after sprint close", run)

    def assert_run_sprint_dependency_release_checkpoint_contract(
        self, run_sprint: str
    ) -> None:
        preparation = run_sprint[
            run_sprint.index("#### Release preparation dependencies") :
            run_sprint.index("## 5. Integrate")
        ]
        self.assertIn("Complete its delivery records", preparation)
        self.assertIn("Do not create or push a release tag", preparation)
        self.assertIn("Publication follows `/close-sprint`", preparation)
        self.assertNotIn("Follow `/release <tag>`", preparation)

    def assert_run_sprint_dependency_prefix_checkpoint_contract(
        self, run_sprint: str
    ) -> None:
        checkpoint = run_sprint[
            run_sprint.index("### Dependency-prefix checkpoint") :
            run_sprint.index("#### Release preparation dependencies")
        ]
        self.assertIn("must become `completed`", checkpoint)
        self.assertIn("reviewed", checkpoint)
        self.assertIn("focused", checkpoint)

    def test_run_sprint_requires_ordinary_dependency_prefix_checkpoints(self) -> None:
        run = (workflow.REPO / ".claude/commands/run-sprint.md").read_text()
        self.assert_run_sprint_dependency_prefix_checkpoint_contract(run)
        with self.assertRaises(AssertionError):
            self.assert_run_sprint_dependency_prefix_checkpoint_contract(
                run.replace("must become `completed`", "may stay reviewed", 1)
            )

    def test_run_sprint_requires_dependency_release_checkpoints(self) -> None:
        run = (workflow.REPO / ".claude/commands/run-sprint.md").read_text()
        self.assert_run_sprint_dependency_release_checkpoint_contract(run)
        with self.assertRaises(AssertionError):
            self.assert_run_sprint_dependency_release_checkpoint_contract(
                run.replace("Publication follows `/close-sprint`", "Publication precedes close", 1)
            )

    def test_existing_hosted_gate_can_use_reviewed_sprint_source(self) -> None:
        run = (workflow.REPO / ".claude/commands/run-sprint.md").read_text()
        checkpoint = run.split("### External CI source availability checkpoint", 1)[1]
        checkpoint = checkpoint.split("For the ordinary final gate", 1)[0]
        new_workflow, existing_workflow = checkpoint.split(
            "**Existing integrated sprint gate.**", 1
        )
        self.assertIn("`external-ci-source-availability` handoff", new_workflow)
        self.assertIn("deterministic hash harness", existing_workflow)
        self.assertIn("does not require a new feature handoff", existing_workflow)
        self.assertIn("fast-forward only that ref to the exact reviewed SHA", checkpoint)
        self.assertIn("runs for another SHA with the same protected source", checkpoint)
        self.assertIn("Wait for earlier applicable attempts to become terminal", checkpoint)
        self.assertIn("Bind actual run and job identities", checkpoint)

    def assert_release_command_notes_contract(self, release: str) -> None:
        self.assertIn("release-notes <requested-tag>", release)
        self.assertIn("render the exact `CHANGELOG.md` body", release)
        approval = release[release.index("## Final approval") : release.index("## Release")]
        self.assertIn("rendered notes from `CHANGELOG.md`", approval)
        publication = release[release.index("## Release") : release.index("## Refused situations")]
        self.assertIn("compare it byte for byte", publication)
        self.assertIn("tagged SHA", publication)

    def test_release_notes_are_checked_before_approval_and_after_publication(
        self,
    ) -> None:
        release = (workflow.REPO / ".claude/commands/release.md").read_text()
        self.assert_release_command_notes_contract(release)
        for before, after in (
            ("render the exact `CHANGELOG.md` body", "skip notes"),
            ("compare it byte for byte", "read it"),
        ):
            with self.assertRaises(AssertionError):
                self.assert_release_command_notes_contract(release.replace(before, after, 1))

    def test_release_notes_command_is_a_generated_agent_ceremony(self) -> None:
        command = (workflow.REPO / ".claude/commands/release-notes.md").read_text()
        self.assertIn("# /release-notes {vX.Y.Z | rpptx-vX.Y.Z}", command)
        self.assertIn("stable rdocx crates, CLI, Python distribution, and", command)
        self.assertIn("incubating OOXML and PowerPoint crates, CLI, Python", command)
        self.assertIn("Historical `py-*` changelog sections remain readable", command)
        adapter = (workflow.REPO / ".agents/skills/release-notes/SKILL.md").read_text()
        self.assertIn("release-notes.md", adapter)

    def test_release_notes_require_complete_reviewed_changelog_sections(self) -> None:
        complete = """# Changelog

## v0.8.0

### Highlights

Stable layout access is now available.

### Added

Document layout accessors.

### Fixed

Source positions survive layout.

### Compatibility

Review the layout source changes before upgrading.

### Contributors

Pedro Assumpcao and the rdocx maintainers.

## rpptx-v0.4.0

### Highlights

The incubating family is now publishable.

### Added

The complete PowerPoint package family.

### Fixed

Publication metadata for the incubating crates.

### Compatibility

This family remains incubating.

### Contributors

The rdocx maintainers.
"""

        stable = workflow.render_release_notes(complete, "v0.8.0")
        incubating = workflow.render_release_notes(complete, "rpptx-v0.4.0")
        expected_stable = """### Highlights

Stable layout access is now available.

### Added

Document layout accessors.

### Fixed

Source positions survive layout.

### Compatibility

Review the layout source changes before upgrading.

### Contributors

Pedro Assumpcao and the rdocx maintainers.
"""
        self.assertEqual(stable, expected_stable)
        self.assertNotIn("## v0.8.0", stable)
        self.assertNotIn("rpptx-v0.4.0", stable)
        self.assertIn("The incubating family is now publishable.", incubating)

        raw_html_with_markdown = (
            "<div hidden>Ignored raw HTML text.</div>\n\n"
            "Stable layout access is now available."
        )
        valid_html = complete.replace(
            "Stable layout access is now available.",
            raw_html_with_markdown,
            1,
        )
        self.assertEqual(
            workflow.render_release_notes(valid_html, "v0.8.0"),
            expected_stable.replace(
                "Stable layout access is now available.",
                raw_html_with_markdown,
                1,
            ),
        )

        section_text = {
            "Highlights": "Stable layout access is now available.",
            "Added": "Document layout accessors.",
            "Fixed": "Source positions survive layout.",
            "Compatibility": (
                "Review the layout source changes before upgrading."
            ),
            "Contributors": "Pedro Assumpcao and the rdocx maintainers.",
        }
        empty_html_forms = {
            "empty-container": "<div></div>",
            "adjacent-empty-forms": (
                "<span></span><br><release-note></release-note><!-- hidden -->"
                "<?empty?><!EMPTY><![CDATA[hidden cdata text]]>"
                "&nbsp;&#32;&#x20;&ZeroWidthSpace;"
            ),
            "non-visible-containers": (
                "<script>hidden script text</script>"
                "<style>hidden style text</style>"
                "<template>hidden template text</template>"
                "<head>hidden head text</head>"
                "<title>hidden title text</title>"
            ),
            "ordinary-container-content": (
                "<div>Visible-looking raw HTML text</div>"
            ),
            "hidden-attribute": "<div hidden>Invisible release notes</div>",
            "hidden-css": (
                '<section style="display: none">Invisible release notes</section>'
            ),
            "iframe-fallback": "<iframe>Fallback release notes</iframe>",
            "noscript-content": "<noscript>Fallback release notes</noscript>",
            "custom-container": (
                "<release-note>Raw custom-element text</release-note>"
            ),
        }
        for heading, original in section_text.items():
            for form, empty_text in empty_html_forms.items():
                mutated = complete.replace(
                    f"### {heading}\n\n{original}",
                    f"### {heading}\n\n{empty_text}",
                    1,
                )
                self.assertNotEqual(mutated, complete)
                with self.subTest(empty_heading=heading, empty_form=form):
                    with self.assertRaisesRegex(
                        ValueError,
                        rf"section `### {re.escape(heading)}` is empty",
                    ):
                        workflow.render_release_notes(mutated, "v0.8.0")

        empty_markdown_forms = {
            "empty-inline-link": "[](https://example.com/release-notes)",
            "reference-definition": (
                "[release-notes]: https://example.com/release-notes"
            ),
            "multiline-reference-definition": (
                "[release-notes]:\n"
                "  <https://example.com/release-notes>\n"
                '  "hidden reference title"'
            ),
            "empty-fence-with-info": "```python\n\n```",
            "adjacent-empty-forms": (
                "[](https://example.com)![](release.png)[][release-notes]<>\n"
                "[release-notes]: https://example.com/release-notes"
            ),
            "empty-list-item": "1. [](https://example.com/release-notes)",
            "escaped-asterisk": r"\*",
            "escaped-backslash": r"\\",
            "escaped-open-bracket": r"\[",
            "escaped-exclamation": r"\!",
            "escape-guard-collision": "\u2060\\*\u2060",
        }
        for heading, original in section_text.items():
            for form, empty_text in empty_markdown_forms.items():
                mutated = complete.replace(
                    f"### {heading}\n\n{original}",
                    f"### {heading}\n\n{empty_text}",
                    1,
                )
                self.assertNotEqual(mutated, complete)
                with self.subTest(empty_markdown_heading=heading, empty_form=form):
                    with self.assertRaisesRegex(
                        ValueError,
                        rf"section `### {re.escape(heading)}` is empty",
                    ):
                        workflow.render_release_notes(mutated, "v0.8.0")

        invisible_code_payloads = {
            "zero-width-space": "\u200b",
            "word-joiner": "\u2060",
            "directional-marks": "\u200e\u200f",
            "directional-isolates": "\u2066\u2069",
            "unicode-spacing": "\u00a0\u202f",
            "soft-hyphen-and-bom": "\u00ad\ufeff",
            "combining-and-variation": "\u0301\ufe0f",
        }
        for heading, original in section_text.items():
            for payload_name, payload in invisible_code_payloads.items():
                for code_form, empty_text in (
                    ("inline", f"`{payload}`"),
                    ("fenced", f"```text\n{payload}\n```"),
                ):
                    mutated = complete.replace(
                        f"### {heading}\n\n{original}",
                        f"### {heading}\n\n{empty_text}",
                        1,
                    )
                    self.assertNotEqual(mutated, complete)
                    with self.subTest(
                        invisible_code_heading=heading,
                        payload=payload_name,
                        code_form=code_form,
                    ):
                        with self.assertRaisesRegex(
                            ValueError,
                            rf"section `### {re.escape(heading)}` is empty",
                        ):
                            workflow.render_release_notes(mutated, "v0.8.0")

        meaningful_markdown_forms = {
            "link-label": (
                "[Stable layout access](https://example.com/release-notes)"
            ),
            "fenced-code": "```html\n<div></div>\n```",
            "inline-code": "`<release-note></release-note>`",
            "inline-symbol": "`✨`",
            "fenced-symbol": "```text\n✨\n```",
            "symbol-with-formatting": "`\u200b✨\u2060`",
            "autolink": "<https://example.com/release-notes>",
            "image-label": "![Stable layout diagram](release.png)",
            "escaped-element": r"\<w:document\>",
            "escaped-custom-element": (
                r"\<release-note\>Visible release words\</release-note\>"
            ),
            "escaped-comment": r"\<!-- Visible release words --\>",
            "escaped-processing-instruction": r"\<?release-notes?\>",
            "escaped-declaration": r"\<!RELEASE-NOTES\>",
            "escaped-cdata": r"\<![CDATA[Visible release words]]\>",
            "escaped-entity": r"\&nbsp;",
            "escaped-brackets": r"\[release\]",
            "escaped-punctuation-before-letters": r"\*release",
            "escaped-punctuation-after-letters": r"release\!",
            "backslash-before-letter": r"\release",
        }
        for form, meaningful_text in meaningful_markdown_forms.items():
            valid_markdown = complete.replace(
                "Stable layout access is now available.",
                meaningful_text,
                1,
            )
            with self.subTest(meaningful_markdown=form):
                self.assertEqual(
                    workflow.render_release_notes(valid_markdown, "v0.8.0"),
                    expected_stable.replace(
                        "Stable layout access is now available.",
                        meaningful_text,
                        1,
                    ),
                )

        commented_duplicate = complete.replace(
            "### Added\n\nDocument layout accessors.",
            "<!--\n### Added\n\nHidden comment text.\n-->\n\n"
            "### Added\n\nDocument layout accessors.",
            1,
        )
        self.assertIn(
            "Document layout accessors.",
            workflow.render_release_notes(commented_duplicate, "v0.8.0"),
        )
        fenced_duplicate = complete.replace(
            "### Added\n\nDocument layout accessors.",
            "````markdown\n```\n### Added\n\nHidden code text.\n````\n\n"
            "### Added\n\nDocument layout accessors.",
            1,
        )
        self.assertIn(
            "Document layout accessors.",
            workflow.render_release_notes(fenced_duplicate, "v0.8.0"),
        )

        for tag in ("script", "pre", "style", "textarea"):
            opener = f'<{tag.upper()} data-release="hidden">'
            raw_block = (
                f"{opener}\n### Added\n\nHidden raw HTML text.\n</{tag}>\n\n"
            )
            raw_duplicate = complete.replace(
                "### Added\n\nDocument layout accessors.",
                raw_block + "### Added\n\nDocument layout accessors.",
                1,
            )
            expected = stable.replace(
                "### Added\n\nDocument layout accessors.",
                raw_block + "### Added\n\nDocument layout accessors.",
                1,
            )
            with self.subTest(raw_html_duplicate=tag):
                self.assertEqual(
                    workflow.render_release_notes(raw_duplicate, "v0.8.0"),
                    expected,
                )

            hidden = f"# Changelog\n\n{opener}\n{complete}\n</{tag}>\n"
            with self.subTest(raw_html_hidden=tag), self.assertRaises(ValueError):
                workflow.render_release_notes(hidden, "v0.8.0")

        compact = "\n".join(line for line in complete.splitlines() if line.strip())
        bounded_raw_blocks = (
            ("container", '<DIV data-release="hidden">', "</DIV>"),
            ("custom-tag", '<release-note data-hidden="true">', "</release-note>"),
            ("processing-instruction", "<?release-notes", "?>"),
            ("declaration", "<!HIDDEN", ">"),
            ("cdata", "<![CDATA[", "]]>")
        )
        for name, opener, closer in bounded_raw_blocks:
            raw_block = (
                f"{opener}\n### Added\nHidden raw block text.\n{closer}\n\n"
            )
            raw_duplicate = complete.replace(
                "### Added\n\nDocument layout accessors.",
                raw_block + "### Added\n\nDocument layout accessors.",
                1,
            )
            expected = stable.replace(
                "### Added\n\nDocument layout accessors.",
                raw_block + "### Added\n\nDocument layout accessors.",
                1,
            )
            with self.subTest(bounded_raw_duplicate=name):
                self.assertEqual(
                    workflow.render_release_notes(raw_duplicate, "v0.8.0"),
                    expected,
                )

            hidden = f"# Changelog\n\n{opener}\n{compact}\n{closer}\n"
            with self.subTest(bounded_raw_hidden=name), self.assertRaises(ValueError):
                workflow.render_release_notes(hidden, "v0.8.0")

        with self.assertRaises(ValueError):
            workflow.render_release_notes(f"<!--\n{complete}\n-->\n", "v0.8.0")
        for marker in ("````", "```````", "~~~~", "~~~~~~~"):
            inner = marker[0] * 3
            fenced = f"# Changelog\n\n{marker}markdown\n{inner}\n{complete}\n{marker}\n"
            with self.subTest(fence=marker), self.assertRaises(ValueError):
                workflow.render_release_notes(fenced, "v0.8.0")

        mutations = {
            "missing-section": complete.replace("### Fixed", "### Repairs", 1),
            "duplicate-section": complete.replace(
                "### Compatibility",
                "### Added\n\nDuplicate entry.\n\n### Compatibility",
                1,
            ),
            "empty-section": complete.replace(
                "### Contributors\n\nPedro Assumpcao and the rdocx maintainers.",
                "### Contributors\n",
                1,
            ),
            "placeholder": complete.replace(
                "Stable layout access is now available.", "TBD", 1
            ),
            "duplicate-tag": complete.replace(
                "## rpptx-v0.4.0", "## v0.8.0\n\nDuplicate.\n\n## rpptx-v0.4.0", 1
            ),
            "duplicate-tag-with-trailing-space": complete.replace(
                "## rpptx-v0.4.0",
                "## v0.8.0   \n\nDuplicate.\n\n## rpptx-v0.4.0",
                1,
            ),
        }
        for name, mutated in mutations.items():
            with self.subTest(name=name), self.assertRaises(ValueError):
                workflow.render_release_notes(mutated, "v0.8.0")

        for invalid in (
            "0.8.0",
            "release-v0.8.0",
            "v0.8",
            "rpptx-v0.4.0-rc1",
            "v01.2.3",
            "v1.02.3",
            "rpptx-v1.2.03",
        ):
            with self.subTest(tag=invalid), self.assertRaises(ValueError):
                workflow.render_release_notes(complete, invalid)

    def test_release_notes_cli_check_and_render_do_not_mutate_the_source(self) -> None:
        sections = "".join(
            f"### {heading}\n\nReviewed {heading.lower()} evidence.\n\n"
            for heading in workflow.RELEASE_NOTE_HEADINGS
        )
        changelog = f"# Changelog\n\n## v1.2.3\n\n{sections}"
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "CHANGELOG.md"
            path.write_text(changelog, encoding="utf-8")
            before = path.read_bytes()
            with patch.object(workflow, "CHANGELOG", path):
                with contextlib.redirect_stdout(io.StringIO()) as output:
                    result = workflow.cmd_release_notes(
                        argparse.Namespace(tag="v1.2.3", check=True, render=False)
                    )
                self.assertEqual(result, 0)
                self.assertEqual(output.getvalue(), "release-notes v1.2.3: ok\n")

                with contextlib.redirect_stdout(io.StringIO()) as output:
                    result = workflow.cmd_release_notes(
                        argparse.Namespace(tag="v1.2.3", check=False, render=True)
                    )
                self.assertEqual(result, 0)
                self.assertEqual(output.getvalue(), sections.rstrip() + "\n")
            self.assertEqual(path.read_bytes(), before)

    def test_publish_workflow_uses_only_rendered_reviewed_release_notes(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assert_release_notes_publish_contract(publish)

        create_step = self.yaml_step(
            self.yaml_block(publish, "  release:"),
            "Create GitHub Release from reviewed notes",
        )
        publish_job = self.yaml_block(publish, "  publish-crates:")
        prepublish_step = self.yaml_step(
            publish_job,
            "Verify reviewed release notes",
        )
        stable_publish_step = self.yaml_step(
            publish_job,
            "Publish stable allowlist",
        )
        incubating_publish_step = self.yaml_step(
            publish_job,
            "Publish incubating allowlist",
        )
        prepublish_after_stable = publish.replace(prepublish_step, "", 1).replace(
            stable_publish_step,
            stable_publish_step + prepublish_step,
            1,
        )
        prepublish_after_incubating = publish.replace(
            prepublish_step,
            "",
            1,
        ).replace(
            incubating_publish_step,
            incubating_publish_step + prepublish_step,
            1,
        )
        render_line = (
            "          python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --render > '
            '"$RUNNER_TEMP/release-notes.md"\n'
        )
        compare_line = (
            "          python3 scripts/sprint_workflow.py release-notes "
            '"${{ github.ref_name }}" --render | cmp - '
            '"$RUNNER_TEMP/release-notes.md"\n'
        )
        release_line = (
            '          gh release create "${{ github.ref_name }}" '
            '"${RUNNER_TEMP}/family-assets/"* --notes-file '
            '"$RUNNER_TEMP/release-notes.md"\n'
        )
        mutations = {
            "missing-prepublish-validation": publish.replace(
                prepublish_step,
                "",
                1,
            ),
            "prepublish-validation-after-stable-publish": prepublish_after_stable,
            "prepublish-validation-after-incubating-publish": (
                prepublish_after_incubating
            ),
            "wrong-prepublish-validator-executable": publish.replace(
                prepublish_step,
                prepublish_step.replace(
                    "python3 scripts/sprint_workflow.py",
                    "echo",
                    1,
                ),
                1,
            ),
            "conditional-prepublish-validation": publish.replace(
                prepublish_step,
                prepublish_step.replace(
                    "        run:",
                    "        if: startsWith(github.ref_name, 'v')\n        run:",
                    1,
                ),
                1,
            ),
            "ignored-prepublish-validation-failure": publish.replace(
                prepublish_step,
                prepublish_step.replace(
                    "        run:",
                    "        continue-on-error: true\n        run:",
                    1,
                ),
                1,
            ),
            "generated-notes": publish.replace(
                '--notes-file "$RUNNER_TEMP/release-notes.md"',
                "--generate-notes",
                1,
            ),
            "missing-extraction": publish.replace(render_line, "", 1),
            "different-notes-file": publish.replace(
                '--notes-file "$RUNNER_TEMP/release-notes.md"',
                '--notes-file "$RUNNER_TEMP/other.md"',
                1,
            ),
            "release-before-byte-comparison": publish.replace(
                compare_line + release_line,
                release_line + compare_line,
                1,
            ),
            "overwrite-rendered-artifact": publish.replace(
                release_line,
                '          printf \'tampered\' > "$RUNNER_TEMP/release-notes.md"\n'
                + release_line,
                1,
            ),
            "wrong-validator-executable": publish.replace(
                "          python3 scripts/sprint_workflow.py release-notes",
                "          echo release-notes",
                1,
            ),
            "unreviewed-step-before-validator": publish.replace(
                create_step,
                "      - name: Replace validator\n"
                "        run: cp other.py scripts/sprint_workflow.py\n"
                + create_step,
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, publish, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_release_notes_publish_contract(mutated)

    def assert_verify_runs_the_release_regressions(self, verify: str) -> None:
        """The local gate must run the module holding the release preflights.

        Extracted so the mutation test can assert this fails when the step is
        removed. A gate that is only wired by prose nobody checks is the defect
        F-X025 exists to close.
        """
        self.assertIn("python3 -m unittest scripts.test_sprint_workflow", verify)

    def assert_ci_runs_golden_png_gate(self, ci: str) -> None:
        job = self.yaml_block(ci, "  test:")
        poppler = self.yaml_step(job, "Install pinned Poppler 26.01.0")
        workspace = self.yaml_step(job, "Run full workspace suite")
        golden = self.yaml_step(job, "Run golden-PNG gate")
        command = "python3 scripts/golden_png_harness.py --check"
        self.assertEqual(ci.count(command), 1)
        self.assertEqual(
            self.yaml_direct_lines(golden, 8),
            (f"run: {command}",),
        )
        self.assertLess(job.index(poppler), job.index(golden))
        self.assertLess(job.index(workspace), job.index(golden))
        self.assert_no_success_short_circuit(self.operative_lines(golden))

    def test_ci_runs_the_golden_png_gate_in_the_pinned_poppler_environment(
        self,
    ) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_ci_runs_golden_png_gate(ci)
        job = self.yaml_block(ci, "  test:")
        golden = self.yaml_step(job, "Run golden-PNG gate")
        poppler = self.yaml_step(job, "Install pinned Poppler 26.01.0")
        mutations = {
            "missing-command": ci.replace(
                "      - name: Run golden-PNG gate\n"
                "        run: python3 scripts/golden_png_harness.py --check\n",
                "",
                1,
            ),
            "before-poppler": ci.replace(golden, "", 1).replace(
                poppler, golden + poppler, 1
            ),
            "missing-check": ci.replace(
                "python3 scripts/golden_png_harness.py --check",
                "python3 scripts/golden_png_harness.py",
                1,
            ),
            "successful-fallback": ci.replace(
                "python3 scripts/golden_png_harness.py --check",
                "python3 scripts/golden_png_harness.py --check || true",
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_ci_runs_golden_png_gate(mutated)

    def assert_ci_runs_release_regressions(self, ci: str) -> None:
        job = self.yaml_block(ci, "  release-regressions:")
        direct = self.yaml_direct_lines(job, 4)
        self.assertEqual(
            direct,
            (
                "if: ${{ !(github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true) }}",
                "name: Release regressions",
                "runs-on: ubuntu-latest",
                "steps:",
            ),
        )
        steps = self.yaml_steps(job)
        self.assertEqual(len(steps), 3)
        self.assertEqual(self.yaml_step_actions(steps[0]), ("actions/checkout@v5",))
        self.assertEqual(
            self.yaml_step_identity(steps[1], 2), "Install cargo-release 1.1.3"
        )
        self.assertEqual(
            self.yaml_direct_lines(steps[1], 8),
            ("run: cargo install cargo-release --version 1.1.3 --locked",),
        )
        self.assertEqual(self.yaml_step_identity(steps[2], 2), "Run release regressions")
        self.assertEqual(
            self.yaml_direct_lines(steps[2], 8),
            ("run: python3 -m unittest scripts.test_sprint_workflow",),
        )
        self.assertNotIn("continue-on-error", job)
        self.assert_no_success_short_circuit(self.operative_lines(steps[1]))
        self.assert_no_success_short_circuit(self.operative_lines(steps[2]))

    def test_ci_runs_release_regressions_in_a_named_job(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )

        self.assert_ci_runs_release_regressions(ci)

    def test_ci_release_regression_job_rejects_wiring_mutations(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        install_step = (
            "      - name: Install cargo-release 1.1.3\n"
            "        run: cargo install cargo-release --version 1.1.3 --locked\n"
        )
        run_step = (
            "      - name: Run release regressions\n"
            "        run: python3 -m unittest scripts.test_sprint_workflow\n"
        )
        mutations = {
            "removed-cargo-release-install": ci.replace(install_step, "", 1),
            "cargo-release-installed-after-regressions": ci.replace(
                install_step + run_step, run_step + install_step, 1
            ),
            "removed-command": ci.replace(
                "python3 -m unittest scripts.test_sprint_workflow", "", 1
            ),
            "narrowed-command": ci.replace(
                "python3 -m unittest scripts.test_sprint_workflow",
                "python3 -m unittest "
                "scripts.test_sprint_workflow.SprintWorkflowTests."
                "test_stable_release_family_is_prepared_at_0_14_0",
                1,
            ),
            "job-condition": ci.replace(
                "  release-regressions:\n",
                "  release-regressions:\n    if: false\n",
                1,
            ),
            "continue-on-error": ci.replace(
                "        run: python3 -m unittest scripts.test_sprint_workflow\n",
                "        continue-on-error: true\n"
                "        run: python3 -m unittest scripts.test_sprint_workflow\n",
                1,
            ),
            "successful-fallback": ci.replace(
                "python3 -m unittest scripts.test_sprint_workflow",
                "python3 -m unittest scripts.test_sprint_workflow || true",
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, ci, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_ci_runs_release_regressions(mutated)

    def test_verify_runs_the_release_regressions(self) -> None:
        # Without this, the preflights that publish.yml invokes by name run for
        # the first time on a tag, after the sprint is closed. S42 is the
        # demonstration: F-X022 moved every version carrier under crates/,
        # passed the whole local gate, and left the incubating preflight and the
        # ci.yml WASM literal asserting the old version.
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )

        self.assert_verify_runs_the_release_regressions(verify)

        removed = verify.replace(
            "python3 -m unittest scripts.test_sprint_workflow", "", 1
        )
        self.assertNotEqual(removed, verify)
        with self.assertRaises(AssertionError):
            self.assert_verify_runs_the_release_regressions(removed)

    def assert_verify_checks_both_wasm_targets(self, verify: str) -> None:
        normalized = " ".join(verify.split())
        self.assertIn(
            "cargo check --target wasm32-unknown-unknown -p rdocx-wasm "
            "-p rpptx-wasm",
            normalized,
        )

    def test_verify_checks_both_wasm_targets(self) -> None:
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )
        self.assert_verify_checks_both_wasm_targets(verify)

        mutated = verify.replace(" -p rpptx-wasm", "", 1)
        self.assertNotEqual(mutated, verify)
        with self.assertRaises(AssertionError):
            self.assert_verify_checks_both_wasm_targets(mutated)

    F325_REDUCED_PRESENTATION_LINTS = (
        "cargo clippy -p rpptx --no-default-features -- -D warnings",
        "cargo clippy -p rpptx-cli -- -D warnings",
        "cargo clippy -p rpptx --no-default-features --features default-template"
        " --test integration -- -D warnings",
    )
    F325_WORKFLOW_KEYS = ("name", "on", "permissions", "env", "jobs")
    F325_WORKFLOW_ENV = ("env:", "  CARGO_TERM_COLOR: always")
    F325_CLIPPY_JOB_LINES = (
        "    if: ${{ !(github.event_name == 'workflow_dispatch'"
        " && inputs.owner_compatibility == true) }}",
        "    name: Clippy",
        "    runs-on: ubuntu-latest",
        "    steps:",
    )
    F325_CLIPPY_STEPS = (
        ("uses: actions/checkout@v5",),
        ("uses: dtolnay/rust-toolchain@stable", "with:", "  components: clippy"),
        ("uses: Swatinem/rust-cache@v2",),
        (
            "run: >-",
            "  cargo clippy --workspace --all-targets --all-features",
            "  --exclude rdocx-py --exclude rpptx-py -- -D warnings",
        ),
        *((f"run: {command}",) for command in F325_REDUCED_PRESENTATION_LINTS),
    )
    F328_DEFAULT_TEMPLATE_SUITE = (
        "cargo test -p rpptx --no-default-features --features default-template"
        " --test integration"
    )
    F328_NO_DEFAULT_FEATURES_JOB_LINES = (
        F325_CLIPPY_JOB_LINES[0],
        "    name: No default features",
        "    runs-on: ubuntu-latest",
        "    steps:",
    )
    F328_NO_DEFAULT_FEATURES_STEPS = (
        ("uses: actions/checkout@v5",),
        ("uses: dtolnay/rust-toolchain@stable",),
        ("uses: Swatinem/rust-cache@v2",),
        ("run: cargo test -p oxml-layout --no-default-features",),
        (
            "uses: astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d",
            "with:",
            '  version: "0.10.2"',
            "  enable-cache: false",
        ),
        ("run: python3 scripts/fetch_pptx_corpus.py",),
        (
            "env:",
            '  UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"',
            '  RUST_MIN_STACK: "8388608"',
            f"run: {F328_DEFAULT_TEMPLATE_SUITE}",
        ),
    )

    def f325_workflow_entries(self, source: str) -> tuple[tuple[str, ...], ...]:
        entries: list[list[str]] = []
        for raw in source.splitlines():
            line = raw.rstrip(" ")
            if not line or line.lstrip(" ").startswith("#"):
                continue
            if not line.startswith(" "):
                entries.append([])
            self.assertTrue(entries, f"F-X325 workflow keys: {raw!r}")
            entries[-1].append(line)
        return tuple(tuple(entry) for entry in entries)

    def f325_job_steps(self, job: str, label: str) -> tuple[tuple[str, ...], ...]:
        """Parse a pinned job's steps exactly, refusing any other shape.

        Each step becomes its key lines relative to the step's key column.
        Block scalar content is kept verbatim, comments and blank lines in it
        included, because YAML treats them as content there. Only ASCII spaces
        are stripped, because YAML keeps every other character as content. A
        step `name:` is dropped only as a plain scalar on one line, so it
        cannot open a quoted scalar that continues past the job's end.
        """
        lines = job.splitlines()
        self.assertIn("    steps:", lines, label)
        steps: list[list[str]] = []
        block_key_indent: int | None = None
        for raw in lines[lines.index("    steps:") + 1 :]:
            line = raw.rstrip(" ")
            indent = len(line) - len(line.lstrip(" "))
            if block_key_indent is not None:
                if not line or indent > block_key_indent:
                    steps[-1].append(line[8:])
                    continue
                block_key_indent = None
            text = line.strip(" ")
            if not text or text.startswith("#"):
                continue
            text = text.split(" #", 1)[0].rstrip(" ")
            if indent == 6 and text.startswith("- "):
                steps.append([])
                text = text[2:]
                indent = 8
            self.assertTrue(steps and indent >= 8, f"{label}: {raw!r}")
            steps[-1].append(" " * (indent - 8) + text)
            if re.search(r":\s+[|>][-+0-9]*$", text):
                block_key_indent = indent
        parsed = []
        for step in steps:
            while step and not step[-1]:
                step.pop()
            entries: list[list[str]] = []
            for line in step:
                if line and not line.startswith(" "):
                    entries.append([line])
                else:
                    entries[-1].append(line)
            parsed.append(
                tuple(
                    line
                    for entry in entries
                    if not (
                        len(entry) == 1
                        and (
                            re.fullmatch(r"name: [A-Za-z0-9][\w .,()/-]*", entry[0])
                            or entry[0] == "working-directory: crates/rpptx"
                        )
                    )
                    for line in entry
                )
            )
        return tuple(parsed)

    def assert_reduced_presentation_profiles_are_linted(
        self, verify: str, ci: str
    ) -> None:
        lint_step = verify.split("2. **Lint.**", 1)[1].split(
            "3. **Run the affected local tests.**", 1
        )[0]
        normalized_lint_step = " ".join(lint_step.split())
        self.assertIn(
            "Under `--full`, and under `--fast` or `--scoped` when `rpptx` or"
            " `rpptx-cli` changed, also run",
            normalized_lint_step,
            "F-X325 verify step 2 clause",
        )
        for command in self.F325_REDUCED_PRESENTATION_LINTS:
            self.assertIn(
                command, normalized_lint_step, "F-X325 verify step 2 command"
            )
        self.assert_f325_workflow_shape(ci)
        self.assert_f325_pinned_job(
            ci,
            "clippy",
            self.F325_CLIPPY_JOB_LINES,
            self.F325_CLIPPY_STEPS,
            "F-X325 clippy",
        )

    def assert_f325_workflow_shape(self, ci: str) -> None:
        entries = self.f325_workflow_entries(ci)
        self.assertEqual(
            tuple(entry[0].split(":", 1)[0] for entry in entries),
            self.F325_WORKFLOW_KEYS,
            "F-X325 workflow keys",
        )
        self.assertEqual(
            entries[self.F325_WORKFLOW_KEYS.index("env")],
            self.F325_WORKFLOW_ENV,
            "F-X325 workflow env",
        )
        jobs = entries[self.F325_WORKFLOW_KEYS.index("jobs")]
        job_names = [
            line[2:].split(":", 1)[0]
            for line in jobs[1:]
            if len(line) - len(line.lstrip(" ")) == 2
        ]
        self.assertEqual(
            [name for name in job_names if not re.fullmatch(r"[A-Za-z_][\w-]*", name)],
            [],
            "F-X325 workflow jobs",
        )
        self.assertEqual(
            sorted(name for name in set(job_names) if job_names.count(name) > 1),
            [],
            "F-X325 workflow jobs",
        )

    def assert_f325_pinned_job(
        self,
        ci: str,
        name: str,
        job_lines: tuple[str, ...],
        steps: tuple[tuple[str, ...], ...],
        label: str,
    ) -> None:
        header = re.search(rf"\n  {re.escape(name)}:\r?\n", ci)
        self.assertIsNotNone(header, f"{label} ascii")
        following = re.compile(r'\n {0,2}[!"$-~]').search(ci, header.end() - 1)
        raw_job = ci[header.start() + 1 : following.start() if following else len(ci)]
        self.assertEqual(
            [
                character
                for character in raw_job
                if not (" " <= character <= "~" or character in "\r\n")
            ],
            [],
            f"{label} ascii",
        )
        raw_lines = raw_job.splitlines()
        header_end = (
            raw_lines.index("    steps:") + 1
            if "    steps:" in raw_lines
            else len(raw_lines)
        )
        self.assertEqual(
            tuple(
                line.split(" #", 1)[0].rstrip(" ")
                for line in raw_lines[1:header_end]
                if line.strip(" ") and not line.lstrip(" ").startswith("#")
            ),
            job_lines,
            f"{label} job lines",
        )
        self.assertEqual(
            self.f325_job_steps(raw_job, f"{label} steps"),
            steps,
            f"{label} steps",
        )
        self.assertEqual(
            [
                line
                for line in raw_lines
                if line.strip(" ") and not line.lstrip(" ").startswith("#")
            ],
            [
                line
                for line in self.yaml_block(ci, f"  {name}:").splitlines()
                if line.strip(" ") and not line.lstrip(" ").startswith("#")
            ],
            f"{label} block",
        )
        self.assert_workflow_scalars_close_on_their_line(ci)

    def test_reduced_presentation_profiles_are_linted(self) -> None:
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_reduced_presentation_profiles_are_linted(verify, ci)
        rpptx_step = "      - run: " + self.F325_REDUCED_PRESENTATION_LINTS[0] + "\n"
        cli_step = "      - run: " + self.F325_REDUCED_PRESENTATION_LINTS[1] + "\n"
        workspace_end = "          --exclude rdocx-py --exclude rpptx-py -- -D warnings\n"
        clippy = self.yaml_block(ci, "  clippy:")
        scoped_clause = (
            "Under `--full`, and under `--fast` or `--scoped` when `rpptx` or\n"
            "   `rpptx-cli` changed, also run"
        )
        lint_sentence = verify.split("   Under `--full`, and under `--fast`", 1)[1].split(
            "\n\n", 1
        )[0]

        def after(step: str, inserted: str) -> str:
            return ci.replace(step, step + inserted, 1)

        def suffix(line: str, added: str) -> str:
            return ci.replace(line, line.removesuffix("\n") + added + "\n", 1)

        def job(inserted: str) -> str:
            return ci.replace(
                clippy, clippy.replace("    steps:\n", inserted + "    steps:\n", 1), 1
            )

        controls = {
            "step-name": after(rpptx_step, "        name: Lint the reduced rpptx graph\n"),
            "step-opened-by-name": ci.replace(
                cli_step,
                "      - name: Lint the ordinary rpptx-cli graph\n"
                + cli_step.replace("      - run:", "        run:", 1),
                1,
            ),
            "step-working-directory": after(
                rpptx_step, "        working-directory: crates/rpptx\n"
            ),
            "step-trailing-comment": suffix(cli_step, " # the ordinary CLI graph"),
            "shallow-comment-between-steps": ci.replace(cli_step, "  # note\n" + cli_step, 1),
        }
        for name, mutated_ci in controls.items():
            self.assertNotEqual(mutated_ci, ci, name)
            with self.subTest(control=name):
                self.assert_reduced_presentation_profiles_are_linted(verify, mutated_ci)

        clause = "F-X325 verify step 2 clause"
        command = "F-X325 verify step 2 command"
        steps = "F-X325 clippy steps"
        job_lines = "F-X325 clippy job lines"
        workflow_keys = "F-X325 workflow keys"
        workflow_env = "F-X325 workflow env"
        ascii_only = "F-X325 clippy ascii"
        workflow_jobs = "F-X325 workflow jobs"
        mutations = {
            "cli-all-targets": (
                verify.replace("-p rpptx-cli -- -D", "-p rpptx-cli --all-targets -- -D", 1),
                ci,
                command,
            ),
            "verify-outside-lint-step": (
                verify.replace("   Under `--full`, and under `--fast`" + lint_sentence, "", 1)
                + "\nUnder `--full`, and under `--fast`" + lint_sentence + "\n",
                ci,
                clause,
            ),
            "verify-full-only": (
                verify.replace(scoped_clause, "Under `--full` only, also run", 1),
                ci,
                clause,
            ),
            "verify-never-run": (verify.replace(scoped_clause, "Never run", 1), ci, clause),
            "ci-step-removed": (verify, ci.replace(rpptx_step, "", 1), steps),
            "ci-step-commented": (
                verify,
                ci.replace(rpptx_step, rpptx_step.replace("- run:", "# - run:", 1), 1),
                steps,
            ),
            "ci-step-or-true": (verify, suffix(cli_step, " || true"), steps),
            "ci-workspace-or-true": (verify, suffix(workspace_end, " || true"), steps),
            "ci-workspace-or-colon": (verify, suffix(workspace_end, " || :"), steps),
            "ci-workspace-or-echo": (verify, suffix(workspace_end, " || echo skipped"), steps),
            "ci-continue-on-error": (
                verify,
                after(rpptx_step, "        continue-on-error: true\n"),
                steps,
            ),
            "ci-step-if-false": (verify, after(rpptx_step, "        if: false\n"), steps),
            "ci-step-if-expression": (
                verify,
                after(rpptx_step, "        if: ${{ false }}\n"),
                steps,
            ),
            "ci-step-if-single-quoted": (
                verify,
                after(rpptx_step, "        'if': false\n"),
                steps,
            ),
            "ci-step-if-double-quoted": (
                verify,
                after(rpptx_step, '        "if": false\n'),
                steps,
            ),
            "ci-step-if-spaced": (verify, after(rpptx_step, "        if : false\n"), steps),
            "ci-continuation-allow-dead-code": (
                verify,
                after(rpptx_step, "          -A dead_code\n"),
                steps,
            ),
            "ci-continuation-cap-lints": (
                verify,
                after(cli_step, "          --cap-lints allow\n"),
                steps,
            ),
            "ci-continuation-or-echo": (
                verify,
                after(cli_step, "          || echo skipped\n"),
                steps,
            ),
            "ci-continuation-pipe": (
                verify,
                after(cli_step, "          | tee /dev/null\n"),
                steps,
            ),
            "ci-workspace-comment-line": (
                verify,
                ci.replace(workspace_end, "          #\n" + workspace_end, 1),
                steps,
            ),
            "ci-step-shell": (verify, after(rpptx_step, "        shell: echo {0}\n"), steps),
            "ci-step-env-rustflags": (
                verify,
                after(cli_step, "        env:\n          RUSTFLAGS: --cap-lints=allow\n"),
                steps,
            ),
            "ci-step-working-directory-elsewhere": (
                verify,
                after(rpptx_step, "        working-directory: crates/rdocx\n"),
                steps,
            ),
            "ci-job-env-rustflags": (
                verify,
                job("    env:\n      RUSTFLAGS: -A dead_code\n"),
                job_lines,
            ),
            "ci-job-defaults-shell": (
                verify,
                job("    defaults:\n      run:\n        shell: echo {0}\n"),
                job_lines,
            ),
            "ci-job-continue-on-error": (
                verify,
                job("    continue-on-error: true\n"),
                job_lines,
            ),
            "ci-workflow-env-rustflags": (
                verify,
                ci.replace(
                    "\nenv:\n",
                    "\nenv:\n  RUSTFLAGS: --cap-lints=allow\n",
                    1,
                ),
                workflow_env,
            ),
            "ci-workflow-defaults-shell": (
                verify,
                ci.replace(
                    "\njobs:\n",
                    "\ndefaults:\n  run:\n    shell: echo {0}\n\njobs:\n",
                    1,
                ),
                workflow_keys,
            ),
            "ci-workflow-env-escaped-rustflags": (
                verify,
                ci.replace(
                    "\nenv:\n",
                    '\nenv:\n  "\\x52USTFLAGS": --cap-lints=allow\n',
                    1,
                ),
                workflow_env,
            ),
            "ci-workflow-defaults-escaped-shell": (
                verify,
                ci.replace(
                    "\njobs:\n",
                    '\ndefaults:\n  run:\n    "\\x73hell": echo {0}\n\njobs:\n',
                    1,
                ),
                workflow_keys,
            ),
            "ci-workflow-escaped-defaults-key": (
                verify,
                ci.replace(
                    "\njobs:\n",
                    '\n"\\x64efaults":\n  run:\n    shell: echo {0}\n\njobs:\n',
                    1,
                ),
                workflow_keys,
            ),
            "ci-job-if-false-kept-exclusion": (
                verify,
                ci.replace(
                    clippy,
                    clippy.replace("    if: ${{ !(", "    if: ${{ false && !(", 1),
                    1,
                ),
                job_lines,
            ),
            "ci-job-if-continuation": (
                verify,
                ci.replace(
                    clippy,
                    clippy.replace("    name: Clippy\n", "      && false\n    name: Clippy\n", 1),
                    1,
                ),
                job_lines,
            ),
            "ci-job-key-after-steps": (
                verify,
                ci.replace(
                    clippy, clippy.rstrip("\n") + "\n    continue-on-error: true\n\n", 1
                ),
                steps,
            ),
            "ci-duplicate-quoted-clippy-job": (
                verify,
                ci.replace(
                    clippy,
                    clippy + '  "clippy":\n    name: Clippy\n    runs-on: ubuntu-latest\n'
                    "    steps:\n      - run: echo skipped\n\n",
                    1,
                ),
                workflow_jobs,
            ),
            "ci-duplicate-plain-clippy-job": (
                verify,
                ci.replace(
                    clippy,
                    clippy + "  clippy:\n    name: Clippy\n    runs-on: ubuntu-latest\n"
                    "    steps:\n      - run: echo skipped\n\n",
                    1,
                ),
                workflow_jobs,
            ),
            "ci-shallow-comment-then-step-if": (
                verify,
                after(cli_step, "  # note\n        if: false\n"),
                steps,
            ),
            "ci-shallow-comment-then-job-env": (
                verify,
                after(cli_step, " # note\n    env:\n      RUSTFLAGS: --cap-lints=allow\n"),
                steps,
            ),
            "ci-shallow-comment-then-job-continue-on-error": (
                verify,
                after(cli_step, "  # note\n    continue-on-error: true\n"),
                steps,
            ),
            "ci-column-zero-comment-then-job-continue-on-error": (
                verify,
                after(cli_step, "# note\n    continue-on-error: true\n"),
                steps,
            ),
            "ci-unterminated-quoted-name": (
                verify,
                after(cli_step, '        name: "x\n y"\n    continue-on-error: true\n'),
                steps,
            ),
            "ci-step-line-separator-comment": (
                verify,
                suffix(cli_step, "\u2028# || echo skipped"),
                ascii_only,
            ),
            "ci-step-line-separator-line-start": (
                verify,
                ci.replace(cli_step, "\u2028" + cli_step, 1),
                ascii_only,
            ),
            "ci-step-trailing-nbsp": (verify, suffix(cli_step, "\u00a0"), ascii_only),
            "ci-quote-swallows-clippy": (
                verify,
                ci.replace(clippy, '      - run: "echo\n' + clippy, 1).replace(
                    cli_step, cli_step + '  # "\n', 1
                ),
                "F-X332 workflow quoting",
            ),
            "ci-explicit-key-swallows-clippy": (
                verify,
                ci.replace(clippy, '      - ? "echo\n' + clippy, 1).replace(
                    cli_step, cli_step + '  # "\n', 1
                ),
                "F-X332 workflow explicit key",
            ),
            "ci-step-trailing-ideographic-space": (
                verify,
                suffix(rpptx_step, "\u3000"),
                ascii_only,
            ),
        }
        for name, (mutated_verify, mutated_ci, check) in mutations.items():
            self.assertNotEqual((mutated_verify, mutated_ci), (verify, ci), name)
            with self.subTest(mutation=name):
                with self.assertRaises(AssertionError) as raised:
                    self.assert_reduced_presentation_profiles_are_linted(
                        mutated_verify, mutated_ci
                    )
                self.assertIn(check, str(raised.exception))

    def assert_default_template_presentation_suite_runs(
        self, verify: str, ci: str
    ) -> None:
        self.assertIn("7. **The no-default-features path.**", verify, "F-X328 verify step 7")
        self.assertIn("8. **The wasm targets.**", verify, "F-X328 verify step 7")
        step = verify.split("7. **The no-default-features path.**", 1)[1].split(
            "8. **The wasm targets.**", 1
        )[0]
        normalized_step = " ".join(step.split())
        self.assertIn(
            "RUST_MIN_STACK=8388608 " + self.F328_DEFAULT_TEMPLATE_SUITE,
            normalized_step,
            "F-X328 verify step 7 command",
        )
        self.assertIn(
            "Run once under `--full`.", normalized_step, "F-X328 verify step 7 clause"
        )
        self.assert_f325_workflow_shape(ci)
        self.assert_f325_pinned_job(
            ci,
            "no-default-features",
            self.F328_NO_DEFAULT_FEATURES_JOB_LINES,
            self.F328_NO_DEFAULT_FEATURES_STEPS,
            "F-X328 no-default-features",
        )

    def test_default_template_presentation_suite_runs(self) -> None:
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        self.assert_default_template_presentation_suite_runs(verify, ci)
        job = self.yaml_block(ci, "  no-default-features:")
        suite_command = "RUST_MIN_STACK=8388608 " + self.F328_DEFAULT_TEMPLATE_SUITE
        suite = "        run: " + self.F328_DEFAULT_TEMPLATE_SUITE + "\n"
        stack = '          RUST_MIN_STACK: "8388608"\n'
        uv_cache = '          UV_CACHE_DIR: "${{ runner.temp }}/uv-cache"\n'
        fetch = (
            "      - name: Fetch pinned presentation corpus\n"
            "        run: python3 scripts/fetch_pptx_corpus.py\n"
        )
        setup = (
            "      - name: Set up uv 0.10.2\n"
            "        uses: astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d"
            " # v10.0.1\n"
            "        with:\n"
            '          version: "0.10.2"\n'
            "          enable-cache: false\n"
        )
        suite_step = (
            "      - name: Test presentations with only the default template\n"
            "        env:\n" + uv_cache + stack + suite
        )
        third_lint = "      - run: " + self.F325_REDUCED_PRESENTATION_LINTS[2] + "\n"
        verify_third_lint = (
            "`cargo\n   clippy -p rpptx --no-default-features --features default-template"
            " --test\n   integration -- -D warnings`"
        )
        step_7 = verify.split("7. **The no-default-features path.**", 1)[1].split(
            "8. **The wasm targets.**", 1
        )[0]
        for fragment in (suite, stack, uv_cache, fetch, setup, suite_step):
            self.assertEqual(job.count(fragment), 1, fragment)
        self.assertEqual(ci.count(third_lint), 1)
        self.assertEqual(verify.count(verify_third_lint), 1)
        self.assertEqual(verify.count(suite_command), 1)

        def in_job(old: str, new: str) -> str:
            return ci.replace(job, job.replace(old, new, 1), 1)

        def job_key(inserted: str) -> str:
            return in_job("    steps:\n", inserted + "    steps:\n")

        def in_step_7(old: str, new: str) -> str:
            return verify.replace(step_7, step_7.replace(old, new, 1), 1)

        controls = {
            "step-name-removed": in_job(
                "      - name: Fetch pinned presentation corpus\n        run:",
                "      - run:",
            ),
            "step-trailing-comment": in_job(
                suite, suite.removesuffix("\n") + " # the reduced profile\n"
            ),
            "shallow-comment-between-steps": in_job(fetch, "  # note\n" + fetch),
        }
        for name, mutated_ci in controls.items():
            self.assertNotEqual(mutated_ci, ci, name)
            with self.subTest(control=name):
                self.assert_default_template_presentation_suite_runs(verify, mutated_ci)

        suite_check = self.assert_default_template_presentation_suite_runs
        lint_check = self.assert_reduced_presentation_profiles_are_linted
        command = "F-X328 verify step 7 command"
        clause = "F-X328 verify step 7 clause"
        steps = "F-X328 no-default-features steps"
        job_lines = "F-X328 no-default-features job lines"
        ascii_only = "F-X328 no-default-features ascii"
        workflow_keys = "F-X325 workflow keys"
        workflow_jobs = "F-X325 workflow jobs"
        mutations = {
            "verify-step-removed": (
                suite_check, verify.replace(suite_command, "", 1), ci, command
            ),
            "verify-outside-step-7": (
                suite_check,
                in_step_7(suite_command, "the suite") + "\n" + suite_command + "\n",
                ci,
                command,
            ),
            "verify-default-stack": (
                suite_check,
                verify.replace(suite_command, self.F328_DEFAULT_TEMPLATE_SUITE, 1),
                ci,
                command,
            ),
            "verify-full-removed": (
                suite_check,
                in_step_7("Run once under `--full`. ", ""),
                ci,
                clause,
            ),
            "ci-suite-removed": (suite_check, verify, in_job(suite_step, ""), steps),
            "ci-suite-commented": (
                suite_check,
                verify,
                in_job(suite, suite.replace("run:", "# run:", 1)),
                steps,
            ),
            "ci-suite-or-true": (
                suite_check,
                verify,
                in_job(suite, suite.replace("integration\n", "integration || true\n")),
                steps,
            ),
            "ci-continue-on-error": (
                suite_check,
                verify,
                in_job(suite, suite + "        continue-on-error: true\n"),
                steps,
            ),
            "ci-no-corpus": (suite_check, verify, in_job(fetch, ""), steps),
            "ci-default-stack": (suite_check, verify, in_job(stack, ""), steps),
            "ci-no-uv": (suite_check, verify, in_job(setup, ""), steps),
            "ci-unpinned-uv": (
                suite_check,
                verify,
                in_job('version: "0.10.2"', 'version: "latest"'),
                steps,
            ),
            "ci-no-uv-cache": (suite_check, verify, in_job(uv_cache, ""), steps),
            "ci-suite-if-false": (
                suite_check,
                verify,
                in_job(suite, suite + "        if: false\n"),
                steps,
            ),
            "ci-fetch-if-false": (
                suite_check,
                verify,
                in_job(fetch, fetch + "        if: false\n"),
                steps,
            ),
            "ci-setup-if-false": (
                suite_check,
                verify,
                in_job(setup, setup + "        if: ${{ false }}\n"),
                steps,
            ),
            "ci-suite-if-quoted": (
                suite_check,
                verify,
                in_job(suite, suite + "        'if': false\n"),
                steps,
            ),
            "ci-setup-other-action": (
                suite_check,
                verify,
                in_job(
                    "astral-sh/setup-uv@20cfd1bf945f4377ade1205e4dbc17946fc9a30d",
                    "astral-sh/setup-uv@v7",
                ),
                steps,
            ),
            "ci-uv-step-after-suite": (
                suite_check,
                verify,
                in_job(setup, "").replace(
                    suite_step, suite_step + setup.removesuffix("\n") + "\n", 1
                ),
                steps,
            ),
            "ci-suite-continuation-skip": (
                suite_check,
                verify,
                in_job(suite, suite + "          -- --skip python_pptx\n"),
                steps,
            ),
            "ci-fetch-continuation-or-true": (
                suite_check,
                verify,
                in_job(fetch, fetch + "          || true\n"),
                steps,
            ),
            "ci-suite-shell": (
                suite_check,
                verify,
                in_job(suite, suite + "        shell: echo {0}\n"),
                steps,
            ),
            "ci-suite-env-rustflags": (
                suite_check,
                verify,
                in_job(stack, stack + "          RUSTFLAGS: --cap-lints=allow\n"),
                steps,
            ),
            "ci-suite-working-directory-elsewhere": (
                suite_check,
                verify,
                in_job(suite, suite + "        working-directory: crates/rdocx\n"),
                steps,
            ),
            "ci-job-env-stack": (
                suite_check,
                verify,
                job_key('    env:\n      RUST_MIN_STACK: "65536"\n'),
                job_lines,
            ),
            "ci-job-defaults-shell": (
                suite_check,
                verify,
                job_key("    defaults:\n      run:\n        shell: echo {0}\n"),
                job_lines,
            ),
            "ci-job-continue-on-error": (
                suite_check,
                verify,
                job_key("    continue-on-error: true\n"),
                job_lines,
            ),
            "ci-job-if-false": (
                suite_check,
                verify,
                in_job("    if: ${{ !(", "    if: ${{ false && !("),
                job_lines,
            ),
            "ci-job-key-after-steps": (
                suite_check,
                verify,
                ci.replace(job, job + "    continue-on-error: true\n", 1),
                steps,
            ),
            "ci-shallow-comment-then-job-continue-on-error": (
                suite_check,
                verify,
                in_job(suite, suite + "  # note\n    continue-on-error: true\n"),
                steps,
            ),
            "ci-duplicate-plain-job": (
                suite_check,
                verify,
                ci.replace(
                    job,
                    job + "\n  no-default-features:\n    name: No default features\n"
                    "    runs-on: ubuntu-latest\n    steps:\n      - run: echo skipped\n",
                    1,
                ),
                workflow_jobs,
            ),
            "ci-duplicate-quoted-job": (
                suite_check,
                verify,
                ci.replace(
                    job,
                    job + '\n  "no-default-features":\n    name: No default features\n'
                    "    runs-on: ubuntu-latest\n    steps:\n      - run: echo skipped\n",
                    1,
                ),
                workflow_jobs,
            ),
            "ci-workflow-defaults-shell": (
                suite_check,
                verify,
                ci.replace(
                    "\njobs:\n", "\ndefaults:\n  run:\n    shell: echo {0}\n\njobs:\n", 1
                ),
                workflow_keys,
            ),
            "ci-suite-trailing-nbsp": (
                suite_check,
                verify,
                in_job(suite, suite.removesuffix("\n") + "\u00a0\n"),
                ascii_only,
            ),
            "ci-suite-line-separator-comment": (
                suite_check,
                verify,
                in_job(suite, suite.removesuffix("\n") + "\u2028# || true\n"),
                ascii_only,
            ),
            "verify-third-lint-removed": (
                lint_check,
                verify.replace(
                    verify_third_lint,
                    "`cargo clippy -p rpptx --no-default-features --features"
                    " default-template --test integration`",
                    1,
                ),
                ci,
                "F-X325 verify step 2 command",
            ),
            "ci-third-lint-removed": (
                lint_check,
                verify,
                ci.replace(third_lint, "", 1),
                "F-X325 clippy steps",
            ),
            "ci-third-lint-if-false": (
                lint_check,
                verify,
                ci.replace(third_lint, third_lint + "        if: false\n", 1),
                "F-X325 clippy steps",
            ),
        }
        for name, (check, mutated_verify, mutated_ci, label) in mutations.items():
            self.assertNotEqual((mutated_verify, mutated_ci), (verify, ci), name)
            with self.subTest(mutation=name):
                with self.assertRaises(AssertionError) as raised:
                    check(mutated_verify, mutated_ci)
                self.assertIn(label, str(raised.exception))

    F332_UNFILTERED = (
        "NO_DEFAULT_FEATURES",
        "RELEASE_REGRESSIONS",
        "CLIPPY",
        "FMT",
        "DOC",
        "PACKAGE_OXML_LAYOUT",
    )
    F332_GATE_ENVIRONMENT = (
        "SEMVER_REQUIRED: ${{ github.repository == 'tensorbee/rdocx' && (github.event_name == 'push' || (github.event_name == 'workflow_dispatch' && inputs.owner_compatibility != true)) }}",
        "SEMVER_LINUX: ${{ needs['semver-linux'].result }}",
        "SEMVER_MACOS: ${{ needs['semver-macos'].result }}",
        "SEMVER_WINDOWS: ${{ needs['semver-windows'].result }}",
        "SEMVER_SIGN: ${{ needs['semver-sign'].result }}",
        "OWNER_MODE: ${{ github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true }}",
        "OWNER_RESULT: ${{ needs['owner-compatibility'].result }}",
        "F283_REQUESTED: ${{ github.event_name == 'workflow_dispatch' && inputs.f283_benchmark == true }}",
        "F283_RESULT: ${{ needs['f283-linux-release-benchmarks'].result }}",
        "F285_REQUESTED: ${{ github.event_name == 'workflow_dispatch' && inputs.f285_benchmark == true }}",
        "F285_RESULT: ${{ needs['f285-linux-release-benchmarks'].result }}",
        "SPRINT_PUBLICATION_REQUIRED: ${{ github.repository == 'tensorbee/rdocx' && ((github.event_name == 'push' "
        "&& github.ref == 'refs/heads/main') || (github.event_name == 'workflow_dispatch' "
        "&& inputs.owner_compatibility == false && (github.ref == 'refs/heads/main' "
        "|| startsWith(github.ref, 'refs/heads/sprint/')))) }}",
        "SPRINT_PUBLICATION_RESULT: ${{ needs['sprint-publication-dry-run'].result }}",
        "NO_DEFAULT_FEATURES_RESULT: ${{ needs['no-default-features'].result }}",
        "RELEASE_REGRESSIONS_RESULT: ${{ needs['release-regressions'].result }}",
        "CLIPPY_RESULT: ${{ needs['clippy'].result }}",
        "FMT_RESULT: ${{ needs['fmt'].result }}",
        "DOC_RESULT: ${{ needs['doc'].result }}",
        "PACKAGE_OXML_LAYOUT_RESULT: ${{ needs['package-oxml-layout'].result }}",
        "EVENT_NAME: ${{ github.event_name }}",
        "CHANGES_RESULT: ${{ needs.changes.result }}",
        "TEST_SELECTED: ${{ needs.changes.outputs.test }}",
        "TEST_RESULT: ${{ needs.test.result }}",
        "MSRV_SELECTED: ${{ needs.changes.outputs.msrv }}",
        "MSRV_RESULT: ${{ needs.msrv.result }}",
        "WASM_SELECTED: ${{ needs.changes.outputs.wasm }}",
        "WASM_RESULT: ${{ needs.wasm.result }}",
        "PYTHON_BINDINGS_SELECTED: ${{ needs.changes.outputs.python_bindings }}",
        "PYTHON_BINDINGS_RESULT: ${{ needs['python-bindings'].result }}",
        "PRESENTATION_FIDELITY_SELECTED: ${{ needs.changes.outputs.presentation_fidelity }}",
        "PRESENTATION_FIDELITY_RESULT: ${{ needs['presentation-fidelity'].result }}",
        "WORD_FIDELITY_SELECTED: ${{ needs.changes.outputs.word_fidelity }}",
        "WORD_FIDELITY_RESULT: ${{ needs['word-fidelity'].result }}",
        "HASH_HARNESS_SELECTED: ${{ needs.changes.outputs.hash_harness }}",
        "HASH_HARNESS_RESULT: ${{ needs['hash-harness'].result }}",
        "SUPPLY_CHAIN_SELECTED: ${{ needs.changes.outputs.supply_chain }}",
        "SUPPLY_CHAIN_RESULT: ${{ needs['supply-chain'].result }}",
        "PROSE_SELECTED: ${{ needs.changes.outputs.prose }}",
        "PROSE_RESULT: ${{ needs.prose.result }}",
    )
    F332_GATE_JOB_LINES = (
        "name: CI gate",
        "if: always()",
        "needs:",
        "runs-on: ubuntu-latest",
        "permissions:",
        "steps:",
    )
    F332_GATE_NEEDS = (
        "changes",
        "owner-compatibility",
        "f283-linux-release-benchmarks",
        "f285-linux-release-benchmarks",
        "sprint-publication-dry-run",
        "semver-linux",
        "semver-macos",
        "semver-windows",
        "semver-sign",
        "no-default-features",
        "release-regressions",
        "clippy",
        "fmt",
        "doc",
        "package-oxml-layout",
        "test",
        "msrv",
        "wasm",
        "python-bindings",
        "presentation-fidelity",
        "word-fidelity",
        "hash-harness",
        "supply-chain",
        "prose",
    )
    F332_GATE_STEPS = (
        "Validate filtered jobs",
        "Checkout exact deciding source",
        "Acquire pinned native policy tools",
        "Consume actual completed signed native union",
    )
    F332_JOB_NAMES = (
        ("changes", "name: Detect changes"),
        ("test", "name: Test"),
        ("python-bindings", "name: Python bindings (${{ matrix.package.distribution }})"),
        ("no-default-features", "name: No default features"),
        ("wasm", "name: WASM"),
        ("release-regressions", "name: Release regressions"),
        ("prose", "name: Prose and generated skills"),
        ("hash-harness", "name: Output stability"),
        ("presentation-fidelity", "name: Presentation fidelity"),
        ("word-fidelity", "name: Word fidelity"),
        ("clippy", "name: Clippy"),
        ("fmt", "name: Rustfmt"),
        ("doc", "name: Docs"),
        ("package-oxml-layout", "name: Package oxml-layout"),
        ("msrv", "name: MSRV (1.93)"),
        ("supply-chain", "name: Supply chain"),
        ("owner-compatibility", "name: Owner unchanged compatibility corpus"),
        ("semver-linux", "name: SemVer native (linux-x86_64)"),
        ("semver-macos", "name: SemVer native (macos-arm64)"),
        ("semver-windows", "name: SemVer native (windows-x86_64)"),
        ("semver-sign", "name: SemVer sign (${{ matrix.target }})"),
        ("f283-linux-release-benchmarks", "name: F283 Linux release benchmarks (optional)"),
        ("f285-linux-release-benchmarks", "name: F285 Linux release benchmarks"),
        ("sprint-publication-dry-run", "name: Workspace publication dry run"),
        ("ci-gate", "name: CI gate"),
    )
    F332_GATE_CHECKS = (
        ("$OWNER_MODE", "OWNER_RESULT", "owner-compatibility"),
        ("$F283_REQUESTED", "F283_RESULT", "f283-linux-release-benchmarks"),
        ("$F285_REQUESTED", "F285_RESULT", "f285-linux-release-benchmarks"),
        ("$SPRINT_PUBLICATION_REQUIRED", "SPRINT_PUBLICATION_RESULT", "sprint-publication-dry-run"),
        ("$SEMVER_REQUIRED", "SEMVER_LINUX", "semver-linux"),
        ("$SEMVER_REQUIRED", "SEMVER_MACOS", "semver-macos"),
        ("$SEMVER_REQUIRED", "SEMVER_WINDOWS", "semver-windows"),
        ("$SEMVER_REQUIRED", "SEMVER_SIGN", "semver-sign"),
        ("$changes_selected", "CHANGES_RESULT", "changes"),
        *(
            ("$unfiltered_selected", f"{key}_RESULT", key.lower().replace("_", "-"))
            for key in F332_UNFILTERED
        ),
        *(
            (f"${job.replace('-', '_')}_selected", f"{job.replace('-', '_').upper()}_RESULT", job)
            for job in (
                "test",
                "msrv",
                "wasm",
                "python-bindings",
                "presentation-fidelity",
                "word-fidelity",
                "hash-harness",
                "supply-chain",
                "prose",
            )
        ),
    )
    F332_GATE_SCRIPT_HEAD = (
        "check_result() {",
        '  local selected="$1"',
        '  local result="$2"',
        '  local job="$3"',
        '  case "$selected:$result" in',
        "    true:success|false:skipped)",
        "      ;;",
        "    *)",
        '      echo "$job was selected=$selected but concluded $result" >&2',
        "      return 1",
        "      ;;",
        "  esac",
        "}",
        'if [ "$OWNER_MODE" = "true" ] && [ "$F283_REQUESTED" = "true" ]; then',
        '  echo "Owner-only mode cannot request F283 benchmarks" >&2',
        "  exit 1",
        "fi",
        'if [ "$F285_REQUESTED" = "true" ] && { [ "$OWNER_MODE" = "true" ] || [ "$F283_REQUESTED" = "true" ]; }; then',
        '  echo "F285 benchmarks require normal CI with the separate F283 job disabled" >&2',
        "  exit 1",
        "fi",
        'if [ "$OWNER_MODE" = "true" ]; then',
        "  changes_selected=false",
        "  unfiltered_selected=false",
        "  test_selected=false",
        "  msrv_selected=false",
        "  wasm_selected=false",
        "  python_bindings_selected=false",
        "  presentation_fidelity_selected=false",
        "  word_fidelity_selected=false",
        "  hash_harness_selected=false",
        "  supply_chain_selected=false",
        "  prose_selected=false",
        'elif [ "$EVENT_NAME" = "schedule" ]; then',
        "  changes_selected=false",
        "  unfiltered_selected=true",
        "  test_selected=false",
        "  msrv_selected=false",
        "  wasm_selected=false",
        "  python_bindings_selected=false",
        "  presentation_fidelity_selected=false",
        "  word_fidelity_selected=false",
        "  hash_harness_selected=false",
        "  supply_chain_selected=true",
        "  prose_selected=false",
        "else",
        "  changes_selected=true",
        "  unfiltered_selected=true",
        '  test_selected="$TEST_SELECTED"',
        '  msrv_selected="$MSRV_SELECTED"',
        '  wasm_selected="$WASM_SELECTED"',
        '  python_bindings_selected="$PYTHON_BINDINGS_SELECTED"',
        '  presentation_fidelity_selected="$PRESENTATION_FIDELITY_SELECTED"',
        '  word_fidelity_selected="$WORD_FIDELITY_SELECTED"',
        '  hash_harness_selected="$HASH_HARNESS_SELECTED"',
        '  supply_chain_selected="$SUPPLY_CHAIN_SELECTED"',
        '  prose_selected="$PROSE_SELECTED"',
        "fi",
    )

    def assert_f332_job_names(self, ci: str) -> None:
        """Pin every job's direct `name:` line as a single-line plain scalar.

        The required check is matched by name, so no second job may render as
        `CI gate`. An escape in a quoted name, a folded or plain multi-line
        name and an expression could all spell it, so each job's name line is
        pinned exactly, and a deeper line directly after it, which would
        continue the scalar, is recorded and refused. A lenient loader keeps
        the last of two equal keys, so every direct key of a job must be a
        plain key with no space before its colon, and none may repeat. A
        second `name` key spelled `name :`, `"name":` or `'name':` is then
        refused.
        """
        jobs = [entry for entry in self.f325_workflow_entries(ci) if entry[0] == "jobs:"]
        self.assertEqual(len(jobs), 1, "F-X332 job names")
        lines = jobs[0][1:]
        names = []
        keys: dict[str | None, list[str]] = {}
        job = None
        for index, line in enumerate(lines):
            indent = len(line) - len(line.lstrip(" "))
            if indent == 2:
                job = line[2:].split(":", 1)[0]
            elif indent == 4:
                self.assertIsNotNone(
                    re.fullmatch(r"    [a-z][a-z0-9-]*:( .*)?", line),
                    f"F-X332 job names: key form in {job}: {line.strip()}",
                )
                key = line[4:].split(":", 1)[0]
                self.assertNotIn(
                    key, keys.setdefault(job, []), f"F-X332 job names: repeated key {key} in {job}"
                )
                keys[job].append(key)
                if key == "name":
                    names.append((job, line[4:]))
                    following = lines[index + 1] if index + 1 < len(lines) else ""
                    if len(following) - len(following.lstrip(" ")) > 4:
                        names.append((job, following.lstrip(" ")))
        self.assertEqual(tuple(names), self.F332_JOB_NAMES, "F-X332 job names")

    def assert_ci_gate_requires_every_job(self, ci: str) -> None:
        """Pin the CI gate's coverage, job keys, steps and script exactly.

        Every other job of the workflow is in `needs`, and the script reads
        each needed result once, in a `check_result` line after the mode
        branches, so no result is read in one mode only. The branches only
        choose whether each job must succeed or must be skipped. No job or
        step may carry `continue-on-error`, which would report a failed job
        as `success` to the gate, and every job's name is pinned, so no other
        job can carry the required check's name.
        """
        jobs = [entry for entry in self.f325_workflow_entries(ci) if entry[0] == "jobs:"]
        self.assertEqual(len(jobs), 1, "F-X332 gate coverage")
        job_names = [
            line[2:].split(":", 1)[0]
            for line in jobs[0][1:]
            if len(line) - len(line.lstrip(" ")) == 2
        ]
        gated = [job for _, _, job in self.F332_GATE_CHECKS]
        self.assertEqual(sorted(job_names), sorted([*gated, "ci-gate"]), "F-X332 gate coverage")
        self.assertEqual(sorted(self.F332_GATE_NEEDS), sorted(gated), "F-X332 gate coverage")
        for _, variable, job in self.F332_GATE_CHECKS:
            self.assertEqual(
                len(
                    {
                        f"{variable}: ${{{{ needs['{job}'].result }}}}",
                        f"{variable}: ${{{{ needs.{job}.result }}}}",
                    }
                    & set(self.F332_GATE_ENVIRONMENT)
                ),
                1,
                "F-X332 gate coverage",
            )
        gate = self.yaml_block(ci, "  ci-gate:")
        self.assertEqual(
            self.yaml_direct_lines(gate, 4), self.F332_GATE_JOB_LINES, "F-X332 gate job lines"
        )
        self.assertEqual(
            self.operative_lines(self.yaml_block(gate, "    permissions:"))[1:],
            ("contents: read", "actions: read"),
            "F-X332 gate job lines",
        )
        self.assertEqual(
            self.operative_lines(self.yaml_block(gate, "    needs:"))[1:],
            tuple(f"- {job}" for job in self.F332_GATE_NEEDS),
            "F-X332 gate needs",
        )
        self.assertEqual(
            [
                line
                for line in self.operative_lines(ci)
                if re.fullmatch(r"(- )?name: *[\"']?CI gate[\"']?", line)
            ],
            ["name: CI gate"],
            "F-X332 gate name",
        )
        self.assert_f332_job_names(ci)
        steps = self.yaml_steps(gate)
        self.assertEqual(
            tuple(self.yaml_step_identity(step, index) for index, step in enumerate(steps)),
            self.F332_GATE_STEPS,
            "F-X332 gate steps",
        )
        self.assertEqual(
            [line for line in self.operative_lines(gate) if "continue-on-error" in line],
            [],
            "F-X332 gate steps",
        )
        self.assertEqual(
            [line for line in self.operative_lines(ci) if "continue-on-error" in line],
            [],
            "F-X332 workflow continue-on-error",
        )
        validate = steps[0]
        self.assertEqual(
            self.yaml_direct_lines(validate, 8),
            ("shell: bash", "env:", "run: |"),
            "F-X332 gate validate keys",
        )
        self.assertEqual(
            self.yaml_direct_lines(self.yaml_block(validate, "        env:"), 10),
            self.F332_GATE_ENVIRONMENT,
            "F-X332 gate environment",
        )
        self.assertEqual(
            tuple(
                line.rstrip(" ")
                for line in self.yaml_run_script(validate).splitlines()
                if line.strip(" ")
            ),
            (
                *self.F332_GATE_SCRIPT_HEAD,
                *(
                    f'check_result "{selector}" "${variable}" {job}'
                    for selector, variable, job in self.F332_GATE_CHECKS
                ),
            ),
            "F-X332 gate script",
        )
        self.assert_workflow_scalars_close_on_their_line(ci)

    def f332_filtered_jobs(self) -> list[str]:
        return [
            selector[1:].removesuffix("_selected")
            for selector, _, _ in self.F332_GATE_CHECKS
            if selector.endswith("_selected")
            and selector not in ("$changes_selected", "$unfiltered_selected")
        ]

    def f332_gate_passes(self, script: str, environment: dict[str, str]) -> bool:
        return (
            subprocess.run(
                ("bash", "--noprofile", "--norc", "-eo", "pipefail", "-c", script),
                env=environment,
                capture_output=True,
                check=False,
            ).returncode
            == 0
        )

    def assert_f332_modes_tell_selectors_apart(
        self, script: str, modes: dict[str, dict[str, str]]
    ) -> None:
        """Require some mode to refuse every filtered selector wired to another job.

        Each `<job>_selected` assignment of the detector branch is rewired to
        every other filtered job's detector output in turn, and at least one
        mode baseline must then fail, so the mode set tells every two job
        selectors apart.
        """
        filtered = self.f332_filtered_jobs()
        for wired in filtered:
            line = f'{wired}_selected="${wired.upper()}_SELECTED"'
            self.assertEqual(script.count(line), 1, line)
            for source in filtered:
                if source != wired:
                    crossed = script.replace(
                        line, f'{wired}_selected="${source.upper()}_SELECTED"', 1
                    )
                    self.assertFalse(
                        all(self.f332_gate_passes(crossed, environment) for environment in modes.values()),
                        f"F-X332 gate modes: {wired} wired to {source} passes every mode",
                    )

    def f332_gate_modes(self) -> dict[str, dict[str, str]]:
        """Return each gate mode's environment with its expected results.

        Four extra pull request modes select the filtered jobs by the bits of
        their position, counted from 1, so every two filtered jobs differ in at
        least one mode. A selector wired to another job's detector output
        then fails one of them.
        """
        selected = {"test": True, "wasm": True, "prose": True}
        results = {job: "success" for job in selected}
        native = {
            "SEMVER_REQUIRED": "true",
            **{key: "success" for key in ("SEMVER_LINUX", "SEMVER_MACOS", "SEMVER_WINDOWS", "SEMVER_SIGN")},
        }
        bits = {}
        for bit in range(4):
            chosen = {
                job: True
                for position, job in enumerate(self.f332_filtered_jobs(), 1)
                if position >> bit & 1
            }
            bits[f"pull_request selection bit {bit}"] = self.ci_gate_environment(
                selected=chosen, results={job: "success" for job in chosen}
            )
        return {
            "pull_request": self.ci_gate_environment(selected=selected, results=results),
            **bits,
            "push": {
                **self.ci_gate_environment(selected=selected, results=results, event_name="push"),
                **native,
                "SPRINT_PUBLICATION_REQUIRED": "true",
                "SPRINT_PUBLICATION_RESULT": "success",
            },
            "schedule": self.ci_gate_environment(
                selected={},
                results={"supply_chain": "success"},
                event_name="schedule",
                changes_result="skipped",
            ),
            "workflow_dispatch": {
                **self.ci_gate_environment(
                    selected=selected, results=results, event_name="workflow_dispatch"
                ),
                **native,
                "F283_REQUESTED": "true",
                "F283_RESULT": "success",
                "SPRINT_PUBLICATION_REQUIRED": "true",
                "SPRINT_PUBLICATION_RESULT": "success",
            },
            "f285_workflow_dispatch": {
                **self.ci_gate_environment(
                    selected=selected, results=results, event_name="workflow_dispatch"
                ),
                **native,
                "F285_REQUESTED": "true",
                "F285_RESULT": "success",
                "SPRINT_PUBLICATION_REQUIRED": "true",
                "SPRINT_PUBLICATION_RESULT": "success",
            },
            "owner": {
                **self.ci_gate_environment(
                    selected={}, results={}, event_name="workflow_dispatch", changes_result="skipped"
                ),
                "OWNER_MODE": "true",
                "OWNER_RESULT": "success",
                **{f"{key}_RESULT": "skipped" for key in self.F332_UNFILTERED},
            },
        }

    def assert_ci_gate_modes(self, script: str) -> None:
        """Run the gate script as GitHub runs `shell: bash`, in every mode.

        Each mode's expected results pass. Every other value of any one
        needed result, an empty one included, fails the gate.
        """
        for mode, environment in self.f332_gate_modes().items():
            self.assertTrue(
                self.f332_gate_passes(script, environment), f"F-X332 gate modes: {mode} refused"
            )
            for _, variable, job in self.F332_GATE_CHECKS:
                for wrong in ("success", "skipped", "failure", "cancelled", ""):
                    if wrong != environment[variable]:
                        self.assertFalse(
                            self.f332_gate_passes(script, {**environment, variable: wrong}),
                            f"F-X332 gate modes: {mode} accepted {job}={wrong or 'empty'}",
                        )

    def test_ci_gate_requires_every_covered_job_in_every_mode(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(encoding="utf-8")
        self.assert_ci_gate_requires_every_job(ci)
        dispatch = self.yaml_block(ci, "  workflow_dispatch:")
        f285_input = self.yaml_block(dispatch, "      f285_benchmark:")
        self.assertEqual(
            tuple(
                line
                for line in self.yaml_direct_lines(f285_input, 8)
                if not line.startswith("description:")
            ),
            ("type: boolean", "default: false"),
            "F285 dispatch input",
        )
        f285_job = self.yaml_block(ci, "  f285-linux-release-benchmarks:")
        self.assertEqual(
            self.operative_lines(self.yaml_block(f285_job, "    if: >-")),
            (
                "if: >-",
                "github.event_name == 'workflow_dispatch' && inputs.f285_benchmark == true &&",
                "inputs.owner_compatibility == false && inputs.f283_benchmark == false &&",
                "github.repository == 'tensorbee/rdocx' && github.ref == 'refs/heads/sprint/s96.1' &&",
                "github.sha == inputs.source_sha && github.ref == inputs.source_ref &&",
                "github.workflow_sha == inputs.workflow_sha",
            ),
            "F285 job requires the exact normal dispatch and source identity",
        )
        packaging_job = self.yaml_block(ci, "  sprint-publication-dry-run:")
        self.assertEqual(
            self.operative_lines(self.yaml_block(packaging_job, "    if: >-")),
            (
                "if: >-",
                "github.repository == 'tensorbee/rdocx' && (",
                "(github.event_name == 'push' && github.ref == 'refs/heads/main') ||",
                "(github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == false &&",
                "(github.ref == 'refs/heads/main' || startsWith(github.ref, 'refs/heads/sprint/')) &&",
                "github.sha == inputs.source_sha && github.ref == inputs.source_ref &&",
                "github.workflow_sha == inputs.workflow_sha))",
            ),
            "Q4023 publication dry run runs on main pushes and on exact normal main or sprint dispatches",
        )
        self.assertNotIn("f285_benchmark", packaging_job)
        gate = self.yaml_block(ci, "  ci-gate:")
        tracked_script = self.yaml_run_script(self.yaml_steps(gate)[0])
        self.assert_ci_gate_modes(tracked_script)
        modes = self.f332_gate_modes()
        self.assert_f332_modes_tell_selectors_apart(tracked_script, modes)
        for bit in range(4):
            dropped = f"pull_request selection bit {bit}"
            with self.subTest(modes=f"{dropped} dropped"):
                with self.assertRaises(AssertionError) as raised:
                    self.assert_f332_modes_tell_selectors_apart(
                        tracked_script,
                        {mode: environment for mode, environment in modes.items() if mode != dropped},
                    )
                self.assertIn("passes every mode", str(raised.exception))
        for path in sorted((workflow.REPO / ".github/workflows").glob("*.yml")):
            if path.name != "ci.yml":
                with self.subTest(workflow=path.name):
                    self.assertNotIn("CI gate", path.read_text(encoding="utf-8"))

        clippy_check = '          check_result "$unfiltered_selected" "$CLIPPY_RESULT" clippy\n'
        owner_branch = "            unfiltered_selected=false\n"
        detector_branch = "            changes_selected=true\n            unfiltered_selected=true\n"
        validate_run = "        shell: bash\n        env:\n          SEMVER_REQUIRED:"
        last_job = "      - name: Consume actual completed signed native union\n"

        def in_gate(old: str, new: str) -> str:
            self.assertEqual(gate.count(old), 1, old)
            return ci.replace(gate, gate.replace(old, new, 1), 1)

        controls = {
            "shallow-comment-between-steps": in_gate(last_job, "  # note\n" + last_job),
            "column-zero-comment-in-needs": in_gate("      - fmt\n", "# note\n      - fmt\n"),
        }
        for label, mutated in controls.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(control=label):
                self.assert_ci_gate_requires_every_job(mutated)

        coverage = "F-X332 gate coverage"
        job_lines = "F-X332 gate job lines"
        needs = "F-X332 gate needs"
        name = "F-X332 gate name"
        steps = "F-X332 gate steps"
        keys = "F-X332 gate validate keys"
        environment = "F-X332 gate environment"
        script = "F-X332 gate script"
        continue_on_error = "F-X332 workflow continue-on-error"
        job_names = "F-X332 job names"
        fmt_check = "      - run: cargo fmt --all -- --check\n"
        changes_name = "    name: Detect changes\n"
        self.assertEqual(ci.count(fmt_check), 1, fmt_check)
        self.assertEqual(ci.count(changes_name), 1, changes_name)
        workflow_lines = ci.split("\n")
        changes_at = workflow_lines.index("  changes:")
        self.assertEqual(workflow_lines[changes_at + 3], "    runs-on: ubuntu-latest")
        changes_head = "\n".join(workflow_lines[changes_at : changes_at + 4]) + "\n"
        doc_head = "    name: Docs\n    runs-on: ubuntu-latest\n"
        for text in (changes_head, doc_head, "    name: Docs\n"):
            self.assertEqual(ci.count(text), 1, text)
        name_mutations = {
            "changes-spaced-name-key-ci-gate": ci.replace(
                changes_name, changes_name + "    name : CI gate\n", 1
            ),
            "changes-double-quoted-name-key-ci-gate": ci.replace(
                changes_name, changes_name + '    "name": CI gate\n', 1
            ),
            "changes-single-quoted-name-key-ci-gate": ci.replace(
                changes_name, changes_name + "    'name': CI gate\n", 1
            ),
            "changes-spaced-name-key-after-runs-on-ci-gate": ci.replace(
                changes_head, changes_head + "    name : CI gate\n", 1
            ),
            "doc-repeated-runs-on": ci.replace(doc_head, doc_head + "    runs-on: ubuntu-latest\n", 1),
            "doc-name-continued": ci.replace("    name: Docs\n", "    name: Docs\n      and more\n", 1),
            "changes-name-escaped-ci-gate": ci.replace(changes_name, '    name: "CI\\x20gate"\n', 1),
            "changes-name-folded-ci-gate": ci.replace(changes_name, "    name: >-\n      CI gate\n", 1),
            "changes-name-plain-two-line-ci-gate": ci.replace(changes_name, "    name: CI\n      gate\n", 1),
            "changes-name-expression-ci-gate": ci.replace(
                changes_name, "    name: ${{ 'CI gate' }}\n", 1
            ),
            "doc-renamed": ci.replace("    name: Docs\n", "    name: Documentation\n", 1),
            "job-added-with-name": ci.replace(
                "\n  ci-gate:\n",
                "\n  extra:\n    name: CI gate check\n    runs-on: ubuntu-latest\n"
                "    steps:\n      - run: echo\n\n  ci-gate:\n",
                1,
            ),
        }
        mutations = {
            "needs-drops-clippy": (in_gate("      - clippy\n", ""), needs, False),
            "needs-duplicates-fmt": (in_gate("      - fmt\n", "      - fmt\n      - fmt\n"), needs, False),
            "job-not-gated": (
                ci.replace(
                    "\n  ci-gate:\n",
                    "\n  lint-extra:\n    name: Extra lint\n    runs-on: ubuntu-latest\n"
                    "    steps:\n      - run: cargo clippy -- -D warnings\n\n  ci-gate:\n",
                    1,
                ),
                coverage,
                False,
            ),
            "clippy-read-only-in-owner-mode": (
                in_gate(
                    owner_branch + "            test_selected=false\n",
                    owner_branch
                    + '            test "$CLIPPY_RESULT" = "skipped"\n'
                    + "            test_selected=false\n",
                ).replace(clippy_check, "", 1),
                script,
                True,
            ),
            "clippy-check-removed": (in_gate(clippy_check, ""), script, True),
            "clippy-or-true": (in_gate(clippy_check, clippy_check[:-1] + " || true\n"), script, True),
            "clippy-or-colon": (in_gate(clippy_check, clippy_check[:-1] + " || :\n"), script, True),
            "skipped-as-success": (
                in_gate("true:success|false:skipped)", "true:success|true:skipped|false:skipped)"),
                script,
                True,
            ),
            "any-skip-accepted": (
                in_gate("true:success|false:skipped)", "true:success|*:skipped)"),
                script,
                True,
            ),
            "unfiltered-skipped-by-design-outside-owner": (
                in_gate(
                    detector_branch,
                    detector_branch.replace("unfiltered_selected=true", "unfiltered_selected=false"),
                ),
                script,
                True,
            ),
            "check-returns-zero": (in_gate("      return 1\n", "      return 0\n"), script, True),
            "errexit-off": (in_gate("          check_result() {\n", "          set +e\n          check_result() {\n"), script, True),
            "early-exit": (
                in_gate(
                    '          check_result "$OWNER_MODE"',
                    '          exit 0\n          check_result "$OWNER_MODE"',
                ),
                script,
                True,
            ),
            "env-rebinds-clippy": (
                in_gate("CLIPPY_RESULT: ${{ needs['clippy'].result }}", "CLIPPY_RESULT: ${{ needs['fmt'].result }}"),
                environment,
                False,
            ),
            "env-owner-mode-constant": (
                in_gate(
                    "OWNER_MODE: ${{ github.event_name == 'workflow_dispatch' && inputs.owner_compatibility == true }}",
                    "OWNER_MODE: ${{ inputs.owner_compatibility == true }}",
                ),
                environment,
                False,
            ),
            "gate-if-success": (in_gate("    if: always()\n", "    if: success()\n"), job_lines, False),
            "gate-continue-on-error": (
                in_gate("    runs-on: ubuntu-latest\n", "    continue-on-error: true\n    runs-on: ubuntu-latest\n"),
                job_lines,
                False,
            ),
            "gate-strategy-matrix": (
                in_gate("    runs-on: ubuntu-latest\n", "    strategy:\n      matrix:\n        shard: [1]\n    runs-on: ubuntu-latest\n"),
                job_lines,
                False,
            ),
            "gate-key-after-shallow-comment": (
                ci.replace(gate, gate.rstrip("\n") + "\n  # note\n    continue-on-error: true\n\n", 1),
                job_lines,
                False,
            ),
            "validate-step-if-false": (in_gate(validate_run, "        if: false\n" + validate_run), keys, False),
            "validate-step-continue-on-error": (
                in_gate(validate_run, "        continue-on-error: true\n" + validate_run),
                steps,
                False,
            ),
            "validate-shell-sh": (in_gate("        shell: bash\n        env:\n          SEMVER", "        shell: sh\n        env:\n          SEMVER"), keys, False),
            "step-before-validate": (
                in_gate(
                    "      - name: Validate filtered jobs\n",
                    '      - name: Prepare\n        run: echo "BASH_ENV=/dev/null" >> "$GITHUB_ENV"\n'
                    "      - name: Validate filtered jobs\n",
                ),
                steps,
                False,
            ),
            "second-ci-gate-name": (ci.replace("    name: Rustfmt\n", "    name: CI gate\n", 1), name, False),
            "quote-swallows-gate": (
                ci.replace("\n  ci-gate:\n", '\n      - run: "echo\n  ci-gate:\n', 1).replace(
                    "      - name: Checkout exact deciding source\n",
                    '  # "\n      - name: Checkout exact deciding source\n',
                    1,
                ),
                "F-X332 workflow quoting",
                False,
            ),
            "msrv-selector-cross-wired": (
                in_gate('msrv_selected="$MSRV_SELECTED"', 'msrv_selected="$PYTHON_BINDINGS_SELECTED"'),
                script,
                True,
            ),
            "test-selector-cross-wired": (
                in_gate('test_selected="$TEST_SELECTED"', 'test_selected="$WASM_SELECTED"'),
                script,
                True,
            ),
            "fmt-job-continue-on-error": (
                ci.replace(fmt_check, fmt_check + "    continue-on-error: true\n", 1),
                continue_on_error,
                False,
            ),
            "fmt-step-continue-on-error": (
                ci.replace(fmt_check, fmt_check + "        continue-on-error: true\n", 1),
                continue_on_error,
                False,
            ),
            "workflow-continue-on-error": (
                ci.replace("\njobs:\n", "\ncontinue-on-error: true\njobs:\n", 1),
                continue_on_error,
                False,
            ),
            "fmt-job-escaped-continue-on-error": (
                ci.replace(fmt_check, fmt_check + '    "continue\\x2Don\\x2Derror": true\n', 1),
                "F-X332 job names: key form",
                False,
            ),
            "fmt-step-escaped-continue-on-error": (
                ci.replace(fmt_check, fmt_check + '        "continue\\x2Don\\x2Derror": true\n', 1),
                "F-X332 workflow escape",
                False,
            ),
            **{
                label: (mutated, job_names, False)
                for label, mutated in name_mutations.items()
                if label != "job-added-with-name"
            },
            "job-added-with-name": (name_mutations["job-added-with-name"], coverage, False),
        }
        for label, mutated in name_mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(job_names=label):
                with self.assertRaises(AssertionError) as raised:
                    self.assert_f332_job_names(mutated)
                self.assertIn(job_names, str(raised.exception))
        for label, (mutated, check, semantic) in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label):
                with self.assertRaises(AssertionError) as raised:
                    self.assert_ci_gate_requires_every_job(mutated)
                self.assertIn(check, str(raised.exception))
                if semantic:
                    mutated_gate = self.yaml_block(mutated, "  ci-gate:")
                    with self.assertRaises(AssertionError) as raised:
                        self.assert_ci_gate_modes(
                            self.yaml_run_script(self.yaml_steps(mutated_gate)[0])
                        )
                    self.assertIn("F-X332 gate modes", str(raised.exception))

    def f332_flow_end(self, text: str, start: int) -> int | None:
        """Return the index just after the node opening at `start`, or None.

        A quote opens a quoted scalar only at a node start: the opening
        position, after a bracket or a comma, or after a `:` that a space
        follows or a quoted or bracketed key precedes. YAML reads a quote
        anywhere else as a literal character of a plain scalar, so such a quote
        is refused here, which keeps this pairing exactly YAML's. None also
        means the node does not close on this line.
        """
        depth = 0
        index = start
        node_start = True
        after_json = False
        while index < len(text):
            character = text[index]
            closes_json = False
            if character in "\"'":
                if not node_start:
                    return None
                if character == '"':
                    index += 1
                    while index < len(text) and text[index] != '"':
                        index += 2 if text[index] == "\\" else 1
                    if index >= len(text):
                        return None
                else:
                    index = text.find("'", index + 1)
                    while index >= 0 and text[index + 1 : index + 2] == "'":
                        index = text.find("'", index + 2)
                    if index < 0:
                        return None
                node_start = False
                closes_json = True
            elif character in "[{":
                depth += 1
                node_start = True
            elif character in "]}":
                depth -= 1
                node_start = False
                closes_json = True
            elif character == ",":
                node_start = True
            elif character == ":":
                node_start = after_json or text[index + 1 : index + 2] in ("", " ")
            elif character != " ":
                node_start = False
            if character != " ":
                after_json = closes_json
            index += 1
            if depth == 0:
                return index
        return None

    F332_NODE_PROPERTIES = {
        "&": "anchor",
        "*": "alias",
        "!": "tag",
        "?": "explicit key",
        "#": "flow comment",
        "\\": "escape",
    }

    def assert_f332_no_node_property(self, node: str, flow: bool, number: int) -> None:
        """Refuse an anchor, alias, tag, explicit key, comment or escape in a node.

        Outside a flow collection only the node's first character can start
        an anchor, alias or tag. Inside a flow collection every `&`, `*`, `!`,
        `?`, `#` and `\\` is refused, quoted parts included, so no reading of
        the collection's quotes or node starts can hide one, no comment can
        hide its real close, and no escape can spell a key. ci.yml's flow
        collections contain none of them.
        """
        found = re.search(r"[&*!?#\\]" if flow else r"^[&*!]", node)
        self.assertIsNone(
            found,
            f"F-X332 workflow {self.F332_NODE_PROPERTIES[found.group(0)] if found else ''}:"
            f" line {number}",
        )

    def assert_workflow_scalars_close_on_their_line(self, source: str) -> None:
        """Refuse YAML whose structure a line based check would misread.

        A quoted scalar or flow collection may span lines in YAML, so a
        lenient loader can read later jobs, keys and comment lines as string
        content while every line based check here still sees them. Such a node
        must close on its line. Block scalar content is skipped, because a
        quote there is literal. A quote or bracket counts only where it opens
        a key or a value. Explicit keys, anchors, aliases and tags are refused
        outright. An explicit key can carry such a swallow, and an alias can
        spell a key, such as `continue-on-error`, whose text appears on no
        line, so a policy that matches the key's text cannot see it. An escape
        in a double-quoted key or inside a flow collection can spell such a
        key too, so it is refused. ci.yml uses none of them.
        """
        self.assertEqual(
            [character for character in source if not (" " <= character <= "~" or character == "\n")],
            [],
            "F-X332 workflow ascii",
        )
        block_key_indent = None
        for number, line in enumerate(source.split("\n"), 1):
            indent = len(line) - len(line.lstrip(" "))
            if block_key_indent is not None:
                if not line.strip(" ") or indent > block_key_indent:
                    continue
                block_key_indent = None
            text = line.strip(" ")
            if not text or text.startswith("#"):
                continue
            while text.startswith("- "):
                text = text[2:].lstrip(" ")
            self.assertFalse(
                text == "?" or text.startswith("? "),
                f"F-X332 workflow explicit key: line {number}",
            )
            column = len(line) - len(text)
            self.assert_f332_no_node_property(text, False, number)
            value = ""
            if text.startswith(("\"", "'", "[", "{")):
                end = self.f332_flow_end(text, 0)
                if text.startswith(("[", "{")):
                    self.assert_f332_no_node_property(text[:end], True, number)
                self.assertIsNotNone(end, f"F-X332 workflow quoting: line {number}")
                rest = text[end:].lstrip(" ")
                if rest.startswith(":"):
                    self.assertNotIn("\\", text[:end], f"F-X332 workflow escape: line {number}")
                    value = rest[1:]
            elif ": " in text:
                value = text.split(": ", 1)[1]
            value = value.lstrip(" ")
            self.assert_f332_no_node_property(value, False, number)
            if value.startswith(("\"", "'", "[", "{")):
                end = self.f332_flow_end(value, 0)
                if value.startswith(("[", "{")):
                    self.assert_f332_no_node_property(value[:end], True, number)
                self.assertIsNotNone(end, f"F-X332 workflow quoting: line {number}")
            elif re.fullmatch(r"[|>][-+0-9]*( +#.*)?", value):
                block_key_indent = column

    def test_ci_workflow_scalars_close_on_their_line(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(encoding="utf-8")
        self.assert_workflow_scalars_close_on_their_line(ci)
        word_end = self.yaml_block(ci, "  word-fidelity:").rstrip("\n") + "\n"
        clippy_end = self.yaml_block(ci, "  clippy:").rstrip("\n") + "\n"
        fmt_header = "    name: Rustfmt\n"
        script_line = "            local selected=\"$1\"\n"

        def swallow(opening: str, closing: str) -> str:
            return ci.replace(word_end, word_end + opening, 1).replace(
                clippy_end, clippy_end + closing, 1
            )

        controls = {
            "block-scalar-unbalanced-quote": ci.replace(script_line, script_line + "            echo \"it's\n", 1),
            "plain-value-quote": ci.replace(fmt_header, "    name: Rustfmt's check\n", 1),
            "quoted-value-hash": ci.replace(fmt_header, '    name: "Rustfmt # check"\n', 1),
            "quoted-value-comment-quote": ci.replace(fmt_header, "    name: \"Rustfmt\" # it's\n", 1),
        }
        for label, mutated in controls.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(control=label):
                self.assert_workflow_scalars_close_on_their_line(mutated)

        quoting = "F-X332 workflow quoting"
        ascii_only = "F-X332 workflow ascii"
        explicit_key = "F-X332 workflow explicit key"
        flow_comment = "F-X332 workflow flow comment"
        anchor = "F-X332 workflow anchor"
        alias = "F-X332 workflow alias"
        tag = "F-X332 workflow tag"
        test_job = self.yaml_block(ci, "  test:")
        epubcheck = self.yaml_step(test_job, "Run pinned EPUBCheck gate").rstrip("\n") + "\n"
        pandoc = self.yaml_step(test_job, "Run pinned Pandoc texmath gate").rstrip("\n") + "\n"
        conformance = "      - name: Run public DOCX authoring conformance\n"
        test_body = test_job.rstrip("\n") + "\n"
        checkout = "    steps:\n      - uses: actions/checkout@v5\n"
        note_anchor = checkout + "        env:\n          NOTE: &k continue-on-error\n"
        fmt_steps = "    name: Rustfmt\n    runs-on: ubuntu-latest\n    steps:\n"

        def fmt_env(line: str) -> str:
            return ci.replace(
                fmt_steps, fmt_steps.replace("    steps:\n", "    env:\n" + line + "    steps:\n"), 1
            )

        escape = "F-X332 workflow escape"
        fmt_check = "      - run: cargo fmt --all -- --check\n"
        doc_run = (
            "      - run: >-\n"
            "          cargo doc --workspace --no-deps --all-features\n"
            "          --exclude rdocx-py --exclude rpptx-py\n"
        )
        readme = "        run: python3 scripts/readme_doctests.py\n"
        for anchor_text in (fmt_check, doc_run, readme):
            self.assertEqual(ci.count(anchor_text), 1, anchor_text)

        def doc_env(opening: str, closing: str) -> str:
            return ci.replace(doc_run, doc_run + "        env:\n" + opening, 1).replace(
                readme, readme + closing, 1
            )

        mutations = {
            "double-quote-swallows-clippy": (swallow('      - run: "echo\n', '  # "\n'), quoting),
            "single-quote-swallows-clippy": (swallow("      - run: 'echo\n", "  # '\n"), quoting),
            "tagged-quote-swallows-clippy": (swallow('      - run: !!str "echo\n', '  # "\n'), tag),
            "escaped-quote-does-not-close": (swallow('      - run: "echo \\"\n', '  # "\n'), quoting),
            "doubled-single-quote-does-not-close": (swallow("      - run: 'it''s\n", "  # '\n"), quoting),
            "quoted-key-swallows-clippy": (swallow('      "run: echo\n', '  # ": x\n'), quoting),
            "flow-sequence-spans-lines": (
                ci.replace("    branches: [main]\n", "    branches: [main,\n      next]\n", 1),
                quoting,
            ),
            "explicit-key-swallows-clippy": (swallow('          ? "start\n', '  # "\n'), explicit_key),
            "dash-explicit-key-swallows-clippy": (swallow('      - ? "start\n', '  # "\n'), explicit_key),
            "explicit-key-swallows-pandoc-step": (
                ci.replace(epubcheck, epubcheck + '        env:\n          ? "x\n', 1).replace(
                    pandoc, pandoc + '      # "\n', 1
                ),
                explicit_key,
            ),
            "alias-key-job-continue-on-error": (
                ci.replace(
                    test_body, test_body.replace(checkout, note_anchor, 1) + "    *k : true\n", 1
                ),
                anchor,
            ),
            "anchor-only": (ci.replace(test_body, test_body.replace(checkout, note_anchor, 1), 1), anchor),
            "alias-without-anchor": (ci.replace(test_body, test_body + "    *k : true\n", 1), alias),
            "tag-key-step-if": (
                ci.replace(
                    test_body,
                    test_body.replace(checkout, checkout + "        !!str if: false\n", 1),
                    1,
                ),
                tag,
            ),
            "flow-sequence-anchor": (
                ci.replace("    branches: [main]\n", "    branches: [&b main]\n", 1),
                anchor,
            ),
            "flow-adjacent-alias-value": (fmt_env('      A: {"x":*b}\n'), alias),
            "flow-apostrophe-anchor": (fmt_env("      A: [it's, &a x, 'y', z's]\n"), anchor),
            "flow-apostrophe-alias-key": (fmt_env("      A: {it's: 1, *k : true, 'q': z's}\n"), alias),
            "flow-explicit-key-alias-mapping": (fmt_env("      A: {? *k : true}\n"), explicit_key),
            "flow-explicit-key-alias-sequence": (fmt_env("      A: [? *k : true]\n"), explicit_key),
            "flow-apostrophe-hides-spanning-quote": (
                ci.replace(epubcheck, epubcheck + "        env:\n          X: [it's, ']\n", 1).replace(
                    pandoc, pandoc + "      # ']\n", 1
                ),
                quoting,
            ),
            "flow-comment-hides-close-mapping": (
                ci.replace(
                    fmt_steps,
                    fmt_steps.replace(
                        "    steps:\n",
                        "    env: {A: b, # }\n      C: d,\n      E: f\n      }\n    steps:\n",
                    ),
                    1,
                ),
                flow_comment,
            ),
            "flow-comment-hides-close-sequence": (
                ci.replace(
                    fmt_steps,
                    fmt_steps.replace("    steps:\n", "    needs: [a, b, # ]\n      c\n      ]\n    steps:\n"),
                    1,
                ),
                flow_comment,
            ),
            "explicit-key-spells-step-if": (
                ci.replace(conformance, conformance + "        ? if\n        : false\n", 1),
                explicit_key,
            ),
            "line-separator": (ci.replace(fmt_header, "    name: Rustfmt\u2028\n", 1), ascii_only),
            "carriage-return": (ci.replace(fmt_header, "    name: Rustfmt\r\n", 1), ascii_only),
            "dash-block-scalar-hides-doc-step-quote": (
                doc_env('          A: "x\n', '      # "\n'),
                quoting,
            ),
            "dash-block-scalar-hides-doc-step-quoted-key": (
                doc_env('          "A": "x\n', '      # "\n'),
                quoting,
            ),
            "flow-colon-quote-swallows-doc-step": (doc_env("          X: [a:', ']\n", "      # ']\n"), quoting),
            "flow-step-alias-spells-continue-on-error": (
                ci.replace(
                    fmt_check,
                    "      - {name: &k continue-on-error, run: echo}\n"
                    "      - {*k : true, run: cargo fmt --all -- --check}\n",
                    1,
                ),
                anchor,
            ),
            "nested-dash-quote-swallows-clippy": (swallow('      - - "start\n', '  # "\n'), quoting),
            "bare-explicit-key-spells-step-if": (
                ci.replace(conformance, conformance + "        ?\n          if\n        : false\n", 1),
                explicit_key,
            ),
            "flow-tag": (fmt_env("      A: [!t x]\n"), tag),
            "escaped-key-spells-continue-on-error": (
                ci.replace(fmt_check, fmt_check + '        "continue\\x2Don\\x2Derror": true\n', 1),
                escape,
            ),
            "flow-escaped-key-spells-continue-on-error": (
                ci.replace(
                    fmt_check,
                    '      - {run: cargo fmt --all -- --check, "continue\\x2Don\\x2Derror": true}\n',
                    1,
                ),
                escape,
            ),
        }
        for label, (mutated, check) in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label):
                with self.assertRaises(AssertionError) as raised:
                    self.assert_workflow_scalars_close_on_their_line(mutated)
                self.assertIn(check, str(raised.exception))

    def test_policies_see_past_shallow_comment_lines(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(encoding="utf-8")
        test_job = self.yaml_block(ci, "  test:")
        pandoc_gate = self.yaml_step(test_job, "Run pinned Pandoc texmath gate")
        large_gate = self.yaml_step(test_job, "Run thousand-page performance gate")
        environment = self.yaml_block(test_job, "    env:")
        source = "a:\n  b: 1\n# column zero\n  # shallow\n  c: 2\n\n  # next\nd:\n"
        self.assertEqual(
            self.yaml_block(source, "a:"),
            "a:\n  b: 1\n# column zero\n  # shallow\n  c: 2\n\n  # next\n",
        )
        self.assertEqual(self.yaml_block("a:\n  b: 1\n\n# next\nd:\n", "a:"), "a:\n  b: 1\n\n")
        hidden_debug = "RUSTFLAGS: -C debug-assertions=off -C overflow-checks=off"
        mutations = {
            "pandoc-gate-continue-on-error": (
                ci.replace(pandoc_gate, pandoc_gate + "      # note\n        continue-on-error: true\n", 1),
                self.assert_pinned_pandoc_ci_gate,
                "'continue-on-error: true'",
            ),
            "large-document-gate-continue-on-error": (
                ci.replace(large_gate, large_gate + "      # note\n        continue-on-error: true\n", 1),
                self.assert_large_document_ci_gate,
                "'continue-on-error: true'",
            ),
            "test-environment-debug-assertions-off": (
                ci.replace(environment, environment + f"    # note\n      {hidden_debug}\n", 1),
                self.assert_native_ci_optimization,
                f"'{hidden_debug}'",
            ),
            "ci-gate-continue-on-error": (
                ci.replace(
                    self.yaml_block(ci, "  ci-gate:"),
                    self.yaml_block(ci, "  ci-gate:").rstrip("\n")
                    + "\n  # note\n    continue-on-error: true\n\n",
                    1,
                ),
                self.assert_ci_gate_requires_every_job,
                "F-X332 gate job lines",
            ),
        }
        for label, (mutated, check, refusal) in mutations.items():
            self.assertNotEqual(mutated, ci, label)
            with self.subTest(mutation=label):
                with self.assertRaises(AssertionError) as raised:
                    check(mutated)
                self.assertIn(refusal, str(raised.exception))

    def test_every_test_publish_yml_names_resolves_to_a_real_test(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        script = (workflow.REPO / "scripts/sprint_workflow.py").read_text()
        self.assertIn('unified-release-family "${{ github.ref_name }}"', wheels)
        self.assertIn('p = sub.add_parser("unified-release-family")', script)
        self.assertIn("def validate_unified_release_family(", script)
        self.assertEqual(wheels.count("scripts.test_sprint_workflow."), 0)

    def test_completed_shared_and_powerpoint_crates_are_publication_candidates(
        self,
    ) -> None:
        incubating_packages = (
            "oxml-core",
            "oxml-opc",
            "oxml-media",
            "oxml-layout",
            "oxml-drawing",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-render",
            "rpptx",
        )

        for name in incubating_packages:
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{name}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertIs(manifest["package"].get("publish"), True, name)

    def test_chart_ownership_uses_shared_crate_and_exact_legacy_shim(self) -> None:
        root_text = (workflow.REPO / "Cargo.toml").read_text(encoding="utf-8")
        root = tomllib.loads(root_text)["workspace"]
        self.assertIn("crates/oxml-chart", root["members"])
        self.assertEqual(
            root["dependencies"]["oxml-chart"],
            {"path": "crates/oxml-chart", "version": "0.17.1"},
        )

        shim = tomllib.loads(
            (workflow.REPO / "crates/rpptx-chart/Cargo.toml").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual(shim["package"]["description"], "deprecated: moved to oxml-chart")
        self.assertEqual(shim["dependencies"], {"oxml-chart": {"workspace": True}})

        for consumer in ("rpptx", "rpptx-layout"):
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{consumer}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertIn("oxml-chart", manifest["dependencies"], consumer)
            self.assertNotIn("rpptx-chart", manifest["dependencies"], consumer)

        for path in (
            "crates/rpptx/src/lib.rs",
            "crates/rpptx-layout/src/context.rs",
            "crates/rpptx-layout/src/lib.rs",
        ):
            source = (workflow.REPO / path).read_text(encoding="utf-8")
            self.assertIn("oxml_chart", source, path)
            self.assertNotIn("rpptx_chart", source, path)

    def test_publish_workflow_routes_exact_dependency_ordered_allowlists(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assert_publish_workflow_contract(publish)

    def test_rust_release_assets_are_complete_family_scoped_and_installable(
        self,
    ) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assert_rust_release_assets_contract(publish)

        mutations = {
            "retired-macos-arm64": publish.replace(
                "runner: macos-26, target: aarch64-apple-darwin, archive: tar.gz",
                "runner: macos-14, target: aarch64-apple-darwin, archive: tar.gz",
                1,
            ),
            "missing-target": publish.replace(
                "          - { label: linux-aarch64, runner: ubuntu-24.04-arm, target: aarch64-unknown-linux-gnu, archive: tar.gz }\n",
                "",
                1,
            ),
            "wrong-family": publish.replace("package=rpptx-cli", "package=rdocx-cli", 1),
            "missing-checksums": publish.replace("sha256sum --check SHA256SUMS", "true", 1),
            "publish-before-assets": publish.replace(
                "    needs: release-assets\n    runs-on: ubuntu-latest",
                "    runs-on: ubuntu-latest", 1,
            ),
            "release-before-assets": publish.replace(
                "needs: [publish-crates, publish-pypi, publish-npm, release-assets]", "needs: publish", 1
            ),
            "unreviewed-readme": publish.replace(
                'normalize_text(payloads["README.md"]) == normalize_text(expected_readme)',
                'payloads["README.md"]',
                1,
            ),
            "unreviewed-license": publish.replace(
                'normalize_text(payloads["LICENSE"]) == normalize_text(expected_license)',
                'payloads["LICENSE"]',
                1,
            ),
        }
        for name, mutated in mutations.items():
            self.assertNotEqual(mutated, publish, name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_rust_release_assets_contract(mutated)

    def test_rpptx_0_13_1_recovery_is_version_aligned_and_line_ending_safe(
        self,
    ) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        self.assertIn("def normalize_text(payload: bytes) -> bytes:", publish)
        self.assertIn('return payload.replace(b"\\r\\n", b"\\n")', publish)
        self.assertIn(
            'normalize_text(payloads["README.md"]) == normalize_text(expected_readme)',
            publish,
        )
        self.assertIn(
            'normalize_text(payloads["LICENSE"]) == normalize_text(expected_license)',
            publish,
        )

        normalized = lambda payload: payload.replace(b"\r\n", b"\n")
        self.assertEqual(normalized(b"reviewed\r\ntext\r\n"), b"reviewed\ntext\n")
        self.assertNotEqual(normalized(b"changed\r\ntext\r\n"), b"reviewed\ntext\n")

        expected_version = "0.17.1"
        for member in (
            "oxml-core",
            "oxml-opc",
            "oxml-media",
            "oxml-layout",
            "oxml-drawing",
            "oxml-pdf",
            "oxml-sml",
            "oxml-cli-support",
            "oxml-chart",
            "rpptx-oxml",
            "rpptx-chart",
            "rpptx-layout",
            "rpptx-render",
            "rpptx",
            "rpptx-cli",
            "rpptx-py",
        ):
            manifest = tomllib.loads(
                (workflow.REPO / f"crates/{member}/Cargo.toml").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(manifest["package"]["version"], expected_version, member)

        wasm = tomllib.loads((workflow.REPO / "crates/rpptx-wasm/Cargo.toml").read_text())
        self.assertEqual(wasm["package"]["version"], expected_version)

        project = tomllib.loads(
            (workflow.REPO / "crates/rpptx-py/pyproject.toml").read_text(
                encoding="utf-8"
            )
        )
        self.assertEqual(project["project"]["version"], expected_version)

        changelog = (workflow.REPO / "CHANGELOG.md").read_text(encoding="utf-8")
        for tag in ("rpptx-v0.12.1", "py-rpptx-v0.12.1"):
            self.assertIsNotNone(workflow.RELEASE_TAG_RE.fullmatch(tag), tag)
            self.assertIn(f"## {tag}\n", changelog)

    def test_publish_workflow_rejects_swapped_namespace_predicates(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        mutated = publish.replace(
            "if: startsWith(github.ref_name, 'v')",
            "if: TEMPORARY_PREDICATE",
            1,
        )
        mutated = mutated.replace(
            "if: startsWith(github.ref_name, 'rpptx-v')",
            "if: startsWith(github.ref_name, 'v')",
            1,
        ).replace(
            "if: TEMPORARY_PREDICATE",
            "if: startsWith(github.ref_name, 'rpptx-v')",
            1,
        )

        with self.assertRaises(AssertionError):
            self.assert_publish_workflow_contract(mutated)

    def test_publish_workflow_rejects_an_extra_package(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        mutated = publish.replace(
            "\n  release:\n",
            "\n      - name: Publish an extra package\n"
            "        if: startsWith(github.ref_name, 'v')\n"
            "        run: |\n"
            "          cargo publish -p rdocx-wasm\n"
            "\n  release:\n",
            1,
        )

        with self.assertRaises(AssertionError):
            self.assert_publish_workflow_contract(mutated)

    def test_publish_workflow_rejects_continue_on_error(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        mutated = publish.replace(
            "      - name: Publish stable allowlist\n",
            "      - name: Publish stable allowlist\n"
            "        continue-on-error: true\n",
            1,
        )

        with self.assertRaises(AssertionError):
            self.assert_publish_workflow_contract(mutated)

    def test_publish_workflow_rejects_successful_fallback_commands(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        mutated = publish.replace(
            "          cargo publish -p rdocx-opc\n",
            "          cargo publish -p rdocx-opc || true\n",
            1,
        )

        with self.assertRaises(AssertionError):
            self.assert_publish_workflow_contract(mutated)

    def test_publish_workflow_preflights_and_propagates_failures(self) -> None:
        wheels = (workflow.REPO / ".github/workflows/wheels.yml").read_text()
        aggregate = self.yaml_block(wheels, "  release-assets:")
        crates = self.yaml_block(wheels, "  publish-crates:")
        hash_step = self.yaml_step(crates, "Verify output stability")
        family_step = self.yaml_step(crates, "Verify selected release family")
        shared_step = self.yaml_step(
            crates, "Verify published shared dependencies for stable release"
        )
        notes_step = self.yaml_step(crates, "Verify reviewed release notes")
        dry_run = self.yaml_step(aggregate, "Verify publication archives")
        stable = self.yaml_step(crates, "Publish stable allowlist")
        incubating = self.yaml_step(crates, "Publish incubating allowlist")
        self.assertLess(crates.index(hash_step), crates.index(family_step))
        self.assertLess(crates.index(family_step), crates.index(shared_step))
        self.assertLess(aggregate.index("Verify exact selected publication set"), aggregate.index(dry_run))
        self.assertLess(aggregate.index(dry_run), aggregate.index("Upload reviewed family assets"))
        self.assertIn("needs: release-assets", crates)
        self.assertLess(crates.index(shared_step), crates.index(stable))
        self.assertLess(crates.index(notes_step), crates.index(stable))
        self.assertIn('unified-release-family "${{ github.ref_name }}"', family_step)
        self.assertIn("if: startsWith(github.ref_name, 'v')", shared_step)
        self.assertIn('subprocess.run(["cargo", "info", f"{name}@{version}"], check=True)', shared_step)
        self.assertIn("cargo publish --workspace --dry-run", dry_run)
        self.assertIn("needs: release-assets", crates)
        self.assertNotIn("continue-on-error", crates)
        self.assert_publish_preflight_contract(wheels)
        for name, before, after in (
            ("missing-family", 'unified-release-family "${{ github.ref_name }}"', "echo ok"),
            ("missing-shared", 'subprocess.run(["cargo", "info", f"{name}@{version}"], check=True)', "pass"),
            ("missing-dry-run", "cargo publish --workspace --dry-run", "echo ok"),
        ):
            with self.subTest(name=name):
                self.assertIn(before, wheels)
                mutated = wheels.replace(before, after, 1)
                with self.assertRaises(AssertionError):
                    candidate = self.yaml_block(mutated, "  publish-crates:")
                    candidate_assets = self.yaml_block(mutated, "  release-assets:")
                    self.assertIn('unified-release-family "${{ github.ref_name }}"', candidate_assets)
                    self.assertIn('unified-release-family "${{ github.ref_name }}"', candidate)
                    self.assertIn('subprocess.run(["cargo", "info", f"{name}@{version}"], check=True)', candidate)
                    self.assert_publish_preflight_contract(mutated)

    def test_publish_workflow_rejects_a_missing_local_patch(self) -> None:
        publish = (workflow.REPO / ".github/workflows/wheels.yml").read_text(
            encoding="utf-8"
        )
        mutated = publish.replace(
            "            --config 'patch.crates-io.oxml-core.path=\"crates/oxml-core\"' \\\n",
            "",
            1,
        )

        with self.assertRaises(AssertionError):
            self.assert_publish_preflight_contract(mutated)

    def test_latest_actual_full_and_metadata_failures_supersede_green(self) -> None:
        green = {"scope": "full", "head": "current", "passed": True}
        data = {"reviews": [{"pass": 1, "blocking": 0, "head": "current"}],
                "verifications": [green, dict(green, passed=False)]}
        self.assertTrue(workflow.closure_evidence_problems(data, "current"))
        data["verifications"].append(dict(green))
        self.assertEqual(workflow.closure_evidence_problems(data, "current"), [])
        data["verifications"].append({"scope": "metadata", "head": "current", "passed": False})
        self.assertTrue(workflow.closure_evidence_problems(data, "current"))
        data["verifications"] = [{"scope": "fast", "head": "current", "passed": True}]
        self.assertTrue(workflow.closure_evidence_problems(data, "current"))

    def test_metadata_reuse_authenticates_actual_temporary_git_history(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            repo = Path(temporary)

            def git(*args: str) -> str:
                return subprocess.run(["git", *args], cwd=repo, check=True,
                                      capture_output=True, text=True).stdout.strip()

            def write(path: str, text: str) -> None:
                target = repo / path
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_text(text)

            def commit() -> str:
                git("add", ".")
                git("commit", "-m", "test metadata boundary")
                return git("rev-parse", "HEAD")

            git("init")
            git("config", "user.name", "Workflow Test")
            git("config", "user.email", "workflow@example.invalid")
            originals = {
                "docs/sprints/CURRENT_SPRINT.md": "# Current Sprint, S01\n",
                "docs/sprints/BACKLOG.md": (
                    "| F-123 | One | S01 | S | pending |\n"
                    "| F-999 | Two | S01 | S | pending |\n"
                ),
                "docs/hld/02-scope-and-non-goals.md": (
                    "| DOCX-002 | package | test | Y | Y | Y | Y | P | package | "
                    "Y | Y | Y | Y | B | B | B | partial | test:evidence | F-999 |\n"
                ),
                "docs/sprints/SPRINT_TRACKER.md": "S01 pending\n",
                "docs/sprints/AS_BUILT.md": "Historical evidence\n",
                ".claude/plans/F-123-design.md": "**Status**: approved\n- [ ] Named assertion\n",
                ".claude/plans/F-999-design.md": "**Status**: approved\n",
                "src/lib.rs": "source\n", "docs/hld/04-model.md": "spec\n",
                "README.md": "readme\n", ".claude/commands/verify.md": "command\n",
                "scripts/example.py": "script\n",
            }
            for path, text in originals.items():
                write(path, text)
            source = commit()
            data = {"sprint": "S01", "features": {"F-123": {}},
                    "reviews": [{"pass": 1, "blocking": 0}],
                    "verifications": [{"scope": "full", "passed": True, "head": source}]}
            record = {"scope": "metadata", "passed": True, "source_head": source, "full_attempt": 0}
            with patch.object(workflow, "REPO", repo):
                write("docs/sprints/BACKLOG.md", originals["docs/sprints/BACKLOG.md"].replace(
                    "| pending |", "| done |", 1))
                write("docs/sprints/AS_BUILT.md", originals["docs/sprints/AS_BUILT.md"] + "Actual PASS at source SHA\n")
                write(".claude/plans/F-123-design.md", "**Status**: completed\n- [x] Named assertion\n")
                write(".claude/reviews/S01-sprint-review-pass-1.md", "**Verdict**: 0 blocking, actual full evidence\n")
                head = commit()
                data["reviews"][-1]["head"] = head
                record["head"] = head
                self.assertEqual(workflow.metadata_reuse_problems(data, head, record), [])
                # Product inputs stayed fixed, but this completion edit breaks
                # the capability policy that the earlier full run observed.
                write("docs/sprints/BACKLOG.md", git(
                    "show", f"{head}:docs/sprints/BACKLOG.md").replace("| pending |", "| done |"))
                invalid_owner = commit()
                problems = workflow.metadata_reuse_problems(data, invalid_owner, record)
                self.assertTrue(any("DOCX-002" in problem for problem in problems), problems)
                git("reset", "--hard", head)
                data["verifications"].append(record)
                self.assertEqual(workflow.closure_evidence_problems(data, head), [])
                self.assertEqual(data["verifications"][0]["head"], source)
                for change in (
                    {"source_head": "0" * 40}, {"full_attempt": None},
                    {"full_attempt": 99}, {"head": source},
                ):
                    candidate = dict(record, **change)
                    if "head" in change:
                        self.assertTrue(workflow.closure_evidence_problems(
                            dict(data, verifications=[data["verifications"][0], candidate]), head))
                    else:
                        self.assertTrue(workflow.metadata_reuse_problems(data, head, candidate))
                data["verifications"].append({"scope": "full", "passed": False, "head": source})
                self.assertTrue(workflow.metadata_reuse_problems(data, head, record))
                data["verifications"].pop()
                write(".claude/reviews/S01-sprint-review-pass-2.md", "**Verdict**: 0 blocking, corrected delivery record\n")
                data["reviews"].append({"pass": 2, "blocking": 0})
                head = commit()
                data["reviews"][-1]["head"] = head
                record["head"] = head
                self.assertEqual(workflow.metadata_reuse_problems(data, head, record), [])
                write("docs/sprints/AS_BUILT.md", git("show", f"{head}:docs/sprints/AS_BUILT.md") + "\nInvalid prose; refused\n")
                invalid_prose = commit()
                self.assertTrue(workflow.metadata_reuse_problems(data, invalid_prose, record))
                git("reset", "--hard", head)
                git("commit", "--allow-empty", "-m", "Invalid prose; refused")
                self.assertTrue(workflow.metadata_reuse_problems(data, git("rev-parse", "HEAD"), record))
                git("reset", "--hard", head)
                write(".claude/reviews/S01-sprint-review-pass-1.md", "Rewritten earlier report\n")
                self.assertTrue(workflow.metadata_reuse_problems(data, commit(), record))
                for path in ("src/lib.rs", "docs/hld/04-model.md", "README.md",
                             ".claude/commands/verify.md", "scripts/example.py",
                             ".claude/plans/F-999-design.md", ".claude/plans/F-123-design.md",
                             "docs/sprints/AS_BUILT.md"):
                    with self.subTest(path=path):
                        git("reset", "--hard", head)
                        write(path, "Semantic replacement\n")
                        changed = commit()
                        self.assertTrue(workflow.metadata_reuse_problems(data, changed, record))
                        # Even a reverted material commit cannot inherit the full run.
                        write(path, git("show", f"{head}:{path}") + "\n")
                        reverted = commit()
                        self.assertTrue(workflow.metadata_reuse_problems(data, reverted, record))
                git("reset", "--hard", head)
                write("README.md", "uncommitted change\n")
                self.assertTrue(workflow.metadata_reuse_problems(data, head, record))

    def test_requested_reviewer_must_match_before_recording_a_sprint_review(self) -> None:
        for reviewer in (None, "grok"):
            data = {"sprint": "S01", "reviewer": "codex", "reviews": []}
            args = argparse.Namespace(sprint="S01", passno=1, blocking=0,
                should_fix=0, nice_to_have=0, extend=False, reviewer=reviewer)
            with self.subTest(reviewer=reviewer), patch.object(workflow, "load", return_value=data), \
                    patch.object(workflow, "git_head", return_value="a" * 40), \
                    patch.object(workflow, "save") as save, self.assertRaises(SystemExit):
                workflow.cmd_record_review(args)
            save.assert_not_called()
            self.assertEqual(data["reviews"], [])
        data = {"sprint": "S01", "reviewer": "codex", "reviews": []}
        args.reviewer = "codex"
        with patch.object(workflow, "load", return_value=data), \
                patch.object(workflow, "git_head", return_value="a" * 40), \
                patch.object(workflow, "save"):
            self.assertEqual(workflow.cmd_record_review(args), 0)
        self.assertEqual(data["reviews"][0]["reviewer"], "codex")

    def test_requested_reviewer_survives_resume_and_blocks_wrong_closure(self) -> None:
        data = {"sprint": "S01", "phase": "design", "reviewer": "codex",
            "features": {}, "reviews": [], "verifications": []}
        args = argparse.Namespace(sprint="S01", resume=True, force=False,
            max_review_passes=3, max_workers=None, reviewer=None)
        with patch.object(workflow, "parse_current_sprint", return_value=("S01", [])), \
                patch.object(workflow, "state_path") as state_path, \
                patch.object(workflow, "load", return_value=data), \
                patch.object(workflow, "save"):
            state_path.return_value.exists.return_value = True
            self.assertEqual(workflow.cmd_init(args), 0)
            self.assertEqual(data["reviewer"], "codex")
            data["reviews"] = [{"pass": 1, "blocking": 0, "head": "current", "reviewer": "grok"}]
            data["verifications"] = [{"scope": "full", "passed": True, "head": "current"}]
            self.assertTrue(any("requested reviewer" in problem for problem in
                workflow.closure_evidence_problems(data, "current")))
            args.reviewer = "grok"
            with self.assertRaises(SystemExit):
                workflow.cmd_init(args)
            data["reviews"][0]["reviewer"] = "codex"
            self.assertEqual(workflow.closure_evidence_problems(data, "current"), [])

    def test_metadata_recorder_requires_explicit_source_anchor(self) -> None:
        self.assertTrue(workflow.metadata_reuse_problems(
            {"verifications": []}, "a" * 40,
            {"source_head": "a" * 40, "full_attempt": None}))
        args = argparse.Namespace(sprint="S01", scope="metadata", passed=True,
                                  harness="unchanged", reuse_from=None)
        with patch.object(workflow, "load", return_value={"verifications": []}), \
             patch.object(workflow, "git_head", return_value="a" * 40), \
             contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit):
                workflow.cmd_record_verification(args)
        args.scope, args.reuse_from = "full", "a" * 40
        with patch.object(workflow, "load", return_value={"verifications": []}), \
             patch.object(workflow, "git_head", return_value="a" * 40), \
             contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit):
                workflow.cmd_record_verification(args)

    def test_final_sprint_handoff_distinguishes_local_from_pending_acceptance(self) -> None:
        handoff = """**F-ID**: F-123
**Owner**: codex
**Branch**: work/f-123-codex
**Worktree**: /tmp/unit
**Base**: abc123
**Head**: def456
**Design plan**: .claude/plans/F-123-design.md
**Microscope**: review, 0 defects, 0 smells
**Verify**: /verify --scoped F-123, local checks pass, final sprint checks pending
**Hash harness**: unchanged
**Test gate**: selected regression cases, pass
**Checkpoint**: sprint-final-acceptance
**Final checks**: workspace all-features and original reporter replay, pending
"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "handoff.md"
            args = argparse.Namespace(path=str(path), fid="F-123")
            path.write_text(handoff)
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(workflow.cmd_validate_handoff(args), 0)
            for old, new in (
                ("**Checkpoint**: sprint-final-acceptance\n", ""),
                ("workspace all-features and original reporter replay, pending", "gates, pending"),
                ("workspace all-features and original reporter replay, pending", "workspace, pass"),
                ("local checks pass, final sprint checks pending", "pass"),
                ("selected regression cases, pass", "complete, pass"),
                ("selected regression cases, pass", "selected regression cases, pending"),
                ("**Final checks**:", "**External gates**:"),
                ("sprint-final-acceptance", "external-ci-source-availability"),
            ):
                with self.subTest(change=(old, new)), contextlib.redirect_stderr(io.StringIO()):
                    path.write_text(handoff.replace(old, new))
                    self.assertEqual(workflow.cmd_validate_handoff(args), 1)

    def test_review_and_verification_evidence_is_bound_to_head(self) -> None:
        data = {
            "reviews": [{"pass": 4, "blocking": 0, "head": "current"}],
            "verifications": [
                {"scope": "full", "passed": True, "head": "current"}
            ],
        }
        self.assertEqual(workflow.closure_evidence_problems(data, "current"), [])

        data["reviews"][-1]["head"] = "reviewed-old"
        data["verifications"][-1]["head"] = "verified-old"
        self.assertEqual(
            workflow.closure_evidence_problems(data, "current"),
            [
                "latest sprint review covered reviewed-old, current HEAD is current",
                "no passing `/verify --full` recorded for current HEAD current",
            ],
        )

    def test_s82_original_issue_closure_ledger_has_resolvable_evidence(self) -> None:
        strategy = (workflow.REPO / "docs/hld/12-testing-strategy.md").read_text(
            encoding="utf-8"
        )
        heading = "### S82 original issue closure ledger\n"
        self.assertTrue(heading in strategy, "missing S82 closure ledger")
        ledger = strategy.split(heading, 1)[1].split("\n## ", 1)[0]
        rows = re.findall(r"^\| #(\d+) \| ([^\n]+) \| (open|closed) \| ([^\n]+) \|$", ledger, re.M)
        expected = set(range(156, 173)) | {215, 216, 217, 226, 227}
        self.assertEqual({int(number) for number, *_ in rows}, expected)
        self.assertEqual(len(rows), len(expected), "duplicate or missing issue row")

        unresolved = {158, 160, 226}
        closed_in_s82 = {156, 164, 166, 169, 170, 217}
        for number_text, result, state, decision in rows:
            number = int(number_text)
            with self.subTest(issue=number):
                if number in unresolved:
                    self.assertTrue(result.startswith("Unresolved."))
                    self.assertEqual((state, decision), ("open", "Keep open"))
                    self.assertIn("F-X", result)
                else:
                    self.assertTrue(result.startswith("Pass."))
                    expected_state = "closed"
                    expected_decision = (
                        "Closed after S82" if number in closed_in_s82 else "Retain closed"
                    )
                    self.assertEqual((state, decision), (expected_state, expected_decision))
                locators = re.findall(r"`([^`]+\.(?:rs|py))::(test_\w+|\w+)`", result)
                if number not in unresolved:
                    self.assertTrue(locators, "passing row has no executable evidence")
                for path, test_name in locators:
                    source = (workflow.REPO / path).read_text(encoding="utf-8")
                    self.assertRegex(source, rf"(?m)^\s*(?:def|fn) {re.escape(test_name)}\(")

        for gate in (
            "test_issue_158_word_fixture_acceptance",
            "test_issue_158_complete_word_workflow",
            "test_issue_158_deck_fixture_acceptance",
        ):
            self.assertIn(gate, ledger)
        self.assertIn("full verification, sprint review", ledger)
        self.assertIn("integrated `main` push", ledger)
        self.assertIn("bookmark_direct_range_reports_the_index_add_bookmark_took", ledger)

    def test_feature_completion_requires_scoped_verification(self) -> None:
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )
        complete = (
            workflow.REPO / ".claude/commands/complete-feature.md"
        ).read_text(encoding="utf-8")
        run_sprint = (
            workflow.REPO / ".claude/commands/run-sprint.md"
        ).read_text(encoding="utf-8")

        self.assertIn("/verify [--fast | --scoped F-XXX | --full]", verify)
        self.assertIn("`--scoped F-XXX` is the feature-completion gate", verify)
        self.assertNotIn("For an uncommitted `--scoped` feature, add `--allow-dirty`", verify)
        self.assertIn("Do not run publication dry runs under `--fast` or `--scoped`", verify)
        self.assertIn("without `--allow-dirty`", " ".join(verify.split()))
        self.assertIn("Actual `/verify --scoped F-XXX` local evidence", complete)
        self.assertIn("Named final sprint checks remain due", complete)
        self.assertIn("run `/verify --full` once", run_sprint)
        self.assertIn("not `--scoped`", run_sprint)

    def test_worker_handoff_accepts_only_matching_scoped_verification(self) -> None:
        handoff = """# F-123 ready for integration

**F-ID**: F-123
**Owner**: codex
**Branch**: work/f-123-codex
**Worktree**: /tmp/rdocx-f123
**Base**: abc123
**Head**: def456
**Design plan**: .claude/plans/F-123-design.md
**Microscope**: .claude/reviews/F-123-all-pass-1.md, 0 defects, 0 smells
**Verify**: /verify --scoped F-123, pass
**Hash harness**: unchanged
**Test gate**: feature_gate, pass
"""
        args = argparse.Namespace(path="", fid="F-123")

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "F-123-ready.md"
            args.path = str(path)
            path.write_text(handoff, encoding="utf-8")
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(workflow.cmd_validate_handoff(args), 0)

            for invalid_verify in (
                "/verify --fast, pass",
                "/verify --scoped F-124, pass",
            ):
                with self.subTest(verify=invalid_verify):
                    path.write_text(
                        handoff.replace(
                            "/verify --scoped F-123, pass", invalid_verify
                        ),
                        encoding="utf-8",
                    )
                    stderr = io.StringIO()
                    with contextlib.redirect_stderr(stderr):
                        self.assertEqual(workflow.cmd_validate_handoff(args), 1)
                    self.assertIn(
                        "Verify must record `/verify --scoped F-123, pass`.",
                        stderr.getvalue(),
                    )

    def test_external_ci_handoff_requires_exact_pending_checkpoint(self) -> None:
        handoff = """**F-ID**: F-123
**Owner**: codex
**Branch**: work/f-123-codex
**Worktree**: /tmp/unit
**Base**: abc123
**Head**: def456
**Design plan**: .claude/plans/F-123-design.md
**Microscope**: review, 0 defects, 0 smells
**Verify**: /verify --scoped F-123, local checks pass, external CI pending
**Hash harness**: unchanged
**Test gate**: executor_controls, pass, external CI pending
**Checkpoint**: external-ci-source-availability
**External gates**: owner-compatibility actual100 qualification, pending
"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "handoff.md"
            args = argparse.Namespace(path=str(path), fid="F-123")
            path.write_text(handoff)
            with contextlib.redirect_stdout(io.StringIO()): self.assertEqual(workflow.cmd_validate_handoff(args), 0)
            for old, new in (
                ("**Checkpoint**: external-ci-source-availability\n", ""),
                ("external-ci-source-availability", "unknown-checkpoint"),
                ("owner-compatibility actual100 qualification, pending", ""),
                ("owner-compatibility actual100 qualification, pending", "external CI, pending"),
                ("local checks pass, external CI pending", "pass"),
                ("executor_controls, pass, external CI pending", "complete, pass, external CI pending"),
                ("executor_controls, pass, external CI pending", "executor_controls, pass"),
            ):
                with self.subTest(change=(old, new)), contextlib.redirect_stderr(io.StringIO()):
                    path.write_text(handoff.replace(old, new))
                    self.assertEqual(workflow.cmd_validate_handoff(args), 1)

    def test_recorded_evidence_captures_head(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            scratch = Path(directory)
            state = {
                "schema_version": workflow.SCHEMA_VERSION,
                "sprint": "S01",
                "phase": "review",
                "max_review_passes": 3,
                "features": {},
                "reviews": [],
                "verifications": [],
            }
            (scratch / "S01-run.json").write_text(json.dumps(state), encoding="utf-8")
            review_args = argparse.Namespace(
                sprint="S01",
                passno=4,
                blocking=0,
                should_fix=0,
                nice_to_have=0,
                extend=True,
            )
            verify_args = argparse.Namespace(
                sprint="S01",
                scope="full",
                passed=True,
                harness="unchanged",
            )

            with (
                patch.object(workflow, "SCRATCH", scratch),
                patch.object(workflow, "git_head", return_value="abc123"),
            ):
                workflow.cmd_record_review(review_args)
                workflow.cmd_record_verification(verify_args)

            saved = json.loads((scratch / "S01-run.json").read_text(encoding="utf-8"))
            self.assertEqual(saved["reviews"][-1]["head"], "abc123")
            self.assertEqual(saved["verifications"][-1]["head"], "abc123")

    def test_run_sprint_phase_sequence_is_accepted(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            scratch = Path(directory)
            state = {
                "schema_version": workflow.SCHEMA_VERSION,
                "sprint": "S01",
                "phase": "design",
                "features": {},
                "reviews": [],
                "verifications": [],
            }
            (scratch / "S01-run.json").write_text(json.dumps(state), encoding="utf-8")

            with patch.object(workflow, "SCRATCH", scratch):
                for phase in (
                    "questions",
                    "implementation",
                    "integration",
                    "verification",
                    "review",
                    "implementation",
                    "integration",
                    "verification",
                    "review",
                    "implementation",
                    "integration",
                    "verification",
                    "review",
                    "ready_to_close",
                ):
                    workflow.cmd_set_phase(argparse.Namespace(sprint="S01", phase=phase))
                    saved = json.loads((scratch / "S01-run.json").read_text(encoding="utf-8"))
                    self.assertEqual(saved["phase"], phase)

    def test_run_sprint_ordinary_dependency_chain_is_accepted(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            scratch = Path(directory)
            state = {
                "schema_version": workflow.SCHEMA_VERSION,
                "sprint": "S01",
                "phase": "implementation",
                "features": {
                    fid: {
                        "state": "approved",
                        "size": "S",
                        "title": title,
                        "owner": "codex",
                    }
                    for fid, title in (
                        ("F-001", "A"),
                        ("F-002", "B depends on A"),
                        ("F-003", "C depends on B"),
                    )
                },
                "reviews": [],
                "verifications": [],
            }
            (scratch / "S01-run.json").write_text(json.dumps(state), encoding="utf-8")

            def mark(fid: str, feature_state: str) -> None:
                workflow.cmd_mark_feature(
                    argparse.Namespace(
                        sprint="S01",
                        fid=fid,
                        state=feature_state,
                        owner=None,
                        clear_owner=feature_state == "completed",
                    )
                )

            with patch.object(workflow, "SCRATCH", scratch):
                for fid in ("F-001", "F-002"):
                    mark(fid, "running")
                    mark(fid, "reviewed")
                    for phase in ("integration", "verification", "review"):
                        workflow.cmd_set_phase(
                            argparse.Namespace(sprint="S01", phase=phase)
                        )
                    mark(fid, "completed")
                    workflow.cmd_set_phase(
                        argparse.Namespace(sprint="S01", phase="implementation")
                    )
                mark("F-003", "running")

            saved = json.loads((scratch / "S01-run.json").read_text(encoding="utf-8"))
            self.assertEqual(saved["features"]["F-001"]["state"], "completed")
            self.assertEqual(saved["features"]["F-002"]["state"], "completed")
            self.assertEqual(saved["features"]["F-003"]["state"], "running")
            self.assertEqual(saved["phase"], "implementation")

    def test_completed_feature_requires_every_delivery_record(self) -> None:
        with tempfile.TemporaryDirectory(dir=workflow.REPO) as directory:
            root = Path(directory)
            current = root / "CURRENT_SPRINT.md"
            backlog = root / "BACKLOG.md"
            tracker = root / "SPRINT_TRACKER.md"
            as_built = root / "AS_BUILT.md"
            plans = root / "plans"
            plans.mkdir()
            current.write_text(
                "# Current Sprint, S01\n\n"
                "| F-ID | Title | Size | Status | Owner |\n"
                "|---|---|---|---|---|\n"
                "| F-001 | Example | S | done | - |\n",
                encoding="utf-8",
            )
            backlog.write_text(
                "| F-ID | Title | Sprint | Size | Status |\n"
                "|---|---|---|---|---|\n"
                "| F-001 | Example | S01 | S | done |\n",
                encoding="utf-8",
            )
            tracker.write_text("| F-001 | S01 | S | 1 | 1 | date | note |\n", encoding="utf-8")
            as_built.write_text("### F-001, Example\n", encoding="utf-8")
            (plans / "F-001-design.md").write_text(
                "**Status**: completed\n", encoding="utf-8"
            )

            with patch.multiple(
                workflow,
                CURRENT_SPRINT=current,
                BACKLOG=backlog,
                SPRINT_TRACKER=tracker,
                AS_BUILT=as_built,
                PLANS=plans,
            ):
                self.assertEqual(workflow.completed_record_problems("S01", "F-001"), [])
                current.write_text(
                    "# Current Sprint, S01\n\n"
                    "| F-ID | Title | Size | Status | Owner |\n"
                    "|---|---|---|---|---|\n"
                    "| F-001 | Example | S | done | |\n",
                    encoding="utf-8",
                )
                self.assertEqual(workflow.completed_record_problems("S01", "F-001"), [])
                current.write_text(
                    "# Current Sprint, S01\n\n"
                    "| F-ID | Title | Size | Status | Owner |\n"
                    "|---|---|---|---|---|\n"
                    "| F-001 | Example | S | done | codex |\n",
                    encoding="utf-8",
                )
                self.assertEqual(
                    workflow.completed_record_problems("S01", "F-001"),
                    ["F-001 is completed but CURRENT_SPRINT.md owner is 'codex'"],
                )
                tracker.write_text("", encoding="utf-8")
                current.write_text(
                    "# Current Sprint, S01\n\n"
                    "| F-ID | Title | Size | Status | Owner |\n"
                    "|---|---|---|---|---|\n"
                    "| F-001 | Example | S | done | |\n",
                    encoding="utf-8",
                )
                self.assertEqual(
                    workflow.completed_record_problems("S01", "F-001"),
                    ["F-001 has no S01 row in SPRINT_TRACKER.md"],
                )

    def test_completed_run_state_requires_a_cleared_owner(self) -> None:
        data = {
            "features": {
                "F-001": {"state": "completed", "owner": None},
                "F-002": {"state": "completed", "owner": "codex"},
                "F-003": {"state": "carried", "owner": "claude"},
            }
        }

        self.assertEqual(
            workflow.completed_owner_problems(data),
            ["F-002 is completed but run-state owner is 'codex'"],
        )

    def test_close_preflight_rejects_a_completed_run_state_owner(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            reviews = Path(directory)
            (reviews / "S01-sprint-review-pass-1.md").write_text(
                "**Verdict**: 0 blocking, 0 should-fix, 0 nice-to-have\n",
                encoding="utf-8",
            )
            data = {
                "phase": "review",
                "features": {
                    "F-001": {"state": "completed", "owner": "codex"},
                    "F-002": {"state": "carried", "owner": "claude"},
                },
                "reviews": [{"pass": 1, "blocking": 0, "head": "current"}],
                "verifications": [
                    {
                        "scope": "full",
                        "passed": True,
                        "harness": "unchanged",
                        "head": "current",
                    }
                ],
            }

            with (
                patch.object(workflow, "load", return_value=data),
                patch.object(workflow, "git_head", return_value="current"),
                patch.object(workflow, "HANDOFFS", reviews / "handoffs"),
                patch.object(workflow, "REVIEWS", reviews),
                patch.object(workflow, "backlog_statuses", return_value={"F-001": "done"}),
                patch.object(workflow, "completed_record_problems", return_value=[]),
                contextlib.redirect_stderr(io.StringIO()),
            ):
                self.assertEqual(
                    workflow.cmd_close_preflight(argparse.Namespace(sprint="S01")),
                    1,
                )
                data["features"]["F-001"]["owner"] = None
                self.assertEqual(
                    workflow.cmd_close_preflight(argparse.Namespace(sprint="S01")),
                    0,
                )

    def repository_path_claims(self, source: str) -> set[str]:
        rooted = re.findall(
            r"(?<![A-Za-z0-9_-])"
            r"((?:\.agents|\.claude|\.github|crates|docs|samples|scripts|target|tools)"
            r"(?:/[A-Za-z0-9_.<>{}*?$-]*)+)",
            source,
        )
        standalone = re.findall(
            r"(?<![/A-Za-z0-9_.-])"
            r"([A-Za-z0-9*?][A-Za-z0-9_.*?-]*\."
            r"(?:crate|json|lock|md|pptx|py|rs|sh|toml|tsv|ttf|yaml|yml)"
            r"(?::[0-9]+(?:-[0-9]+)?)?)(?![A-Za-z0-9_.-])",
            source,
        )
        return {claim.rstrip(".,:;)") for claim in rooted + standalone}

    def assert_repository_path_claims_resolve(
        self,
        source: str,
        *,
        generated_claims: set[str],
    ) -> set[str]:
        claims = self.repository_path_claims(source)
        self.assertTrue(claims)
        tracked = subprocess.run(
            ["git", "ls-files"],
            cwd=workflow.REPO,
            check=True,
            capture_output=True,
            text=True,
        ).stdout.splitlines()
        tracked_names = {Path(path).name for path in tracked}
        found_generated: set[str] = set()
        for claim in claims:
            path = re.sub(r":[0-9]+(?:-[0-9]+)?$", "", claim)
            if path in generated_claims:
                found_generated.add(path)
                continue
            if path.startswith(("samples/", "target/")):
                self.fail(f"unrecognised generated path claim: {claim}")
            if any(marker in path for marker in ("*", "?")):
                self.assertTrue(tuple(workflow.REPO.glob(path)), claim)
                continue
            if any(marker in path for marker in ("<", "{", "$")):
                static_prefix = re.split(r"[<{$]", path, maxsplit=1)[0].rstrip("/")
                self.assertTrue(static_prefix, claim)
                self.assertTrue((workflow.REPO / static_prefix).exists(), claim)
                continue
            if "/" in path:
                self.assertTrue((workflow.REPO / path.rstrip("/")).exists(), claim)
                continue
            self.assertIn(path, tracked_names, claim)
        self.assertEqual(found_generated, generated_claims)
        return claims

    def assert_agent_facing_repository_claims(
        self,
        *,
        claude: str | None = None,
        verify: str | None = None,
    ) -> None:
        if claude is None:
            claude = (workflow.REPO / "CLAUDE.md").read_text(encoding="utf-8")
        if verify is None:
            verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
                encoding="utf-8"
            )
        root = tomllib.loads(
            (workflow.REPO / "Cargo.toml").read_text(encoding="utf-8")
        )
        workspace = root["workspace"]
        workspace_version = workspace["package"]["version"]
        packages: dict[str, tuple[Path, dict[str, object]]] = {}
        for member in workspace["members"]:
            member_path = workflow.REPO / member
            manifest = tomllib.loads(
                (member_path / "Cargo.toml").read_text(encoding="utf-8")
            )
            packages[manifest["package"]["name"]] = (member_path, manifest)

        claude_paths = self.assert_repository_path_claims_resolve(
            claude,
            generated_claims={"samples/"},
        )
        verify_paths = self.assert_repository_path_claims_resolve(
            verify,
            generated_claims={
                "*.crate",
                "target/package",
                ".claude/scratch/<F-ID>-progress.md",
            },
        )
        self.assertIn("docs/hld/00-vision.md", claude_paths)
        self.assertIn(".github/workflows/wheels.yml", verify_paths)
        self.assertIn("scripts/hash_harness.py", verify_paths)

        stated_versions = re.findall(
            r"prepared\s+at\s+([0-9]+\.[0-9]+\.[0-9]+) "
            r"across the exact seven-package stable family",
            claude,
        )
        self.assertEqual(stated_versions, [workspace_version])
        self.assertIn(
            "attempt published only `rdocx-opc` and `rdocx-oxml`",
            claude,
        )
        for name, (_, manifest) in packages.items():
            if not name.startswith("rdocx") or name == "rdocx-py":
                continue
            version = manifest["package"]["version"]
            effective_version = (
                workspace_version
                if isinstance(version, dict) and version.get("workspace")
                else version
            )
            self.assertEqual(effective_version, workspace_version, name)

        font_claims = re.findall(r"`(crates/[^`]+/fonts/)`", claude)
        self.assertEqual(font_claims, ["crates/oxml-layout/fonts/"])
        font_package = Path(font_claims[0]).parts[1]
        font_path, font_manifest = packages[font_package]
        features = font_manifest.get("features", {})
        self.assertIn("system-fonts", features)
        self.assertNotIn("bundled-fonts", features)
        claimed_font_count = re.findall(r"([0-9]+) bundled TTFs", claude)
        self.assertEqual(claimed_font_count, ["32"])
        fonts = font_path / "fonts"
        self.assertEqual(len(tuple(fonts.glob("*.ttf"))), int(claimed_font_count[0]))
        for legal_file in (
            "LICENSE-Caladea",
            "NOTICE-Caladea",
            "LICENSE-Carlito",
            "LICENSE-Liberation",
            "LICENSE-Noto",
            "NOTICE-Noto",
            "SUBSET-NotoSansSC.md",
        ):
            self.assertTrue((fonts / legal_file).is_file(), legal_file)

        feature_claims = set(re.findall(r"`([a-z0-9-]+)` feature", claude))
        self.assertIn("system-fonts", feature_claims)
        available_features = {
            feature
            for _, manifest in packages.values()
            for feature in manifest.get("features", {})
        }
        self.assertLessEqual(feature_claims, available_features)

        verify_packages = re.findall(
            r"(?:-p|--package) ([a-z0-9][a-z0-9-]+)", verify
        )
        self.assertTrue(verify_packages)
        for package in verify_packages:
            self.assertIn(package, packages)
        no_default_packages = re.findall(
            r"cargo test -p ([a-z0-9-]+) --no-default-features", verify
        )
        self.assertEqual(no_default_packages, ["oxml-layout", "rpptx"])

    def test_agent_facing_repository_claims_resolve_against_the_workspace(
        self,
    ) -> None:
        self.assert_agent_facing_repository_claims()

    def test_agent_facing_claim_contract_rejects_stale_mutations(self) -> None:
        claude = (workflow.REPO / "CLAUDE.md").read_text(encoding="utf-8")
        verify = (workflow.REPO / ".claude/commands/verify.md").read_text(
            encoding="utf-8"
        )
        mutations = {
            "path": (
                claude.replace(
                    "crates/oxml-layout/fonts/",
                    "crates/rdocx-layout/fonts/",
                    1,
                ),
                verify,
            ),
            "non-crates-path": (
                claude.replace(
                    "docs/hld/00-vision.md",
                    "docs/hld/00-missing.md",
                    1,
                ),
                verify,
            ),
            "verify-path": (
                claude,
                verify.replace(
                    ".github/workflows/wheels.yml",
                    ".github/workflows/missing.yml",
                    1,
                ),
            ),
            "ignored-scratch-path": (
                claude,
                verify.replace(
                    ".claude/scratch/<F-ID>-progress.md",
                    ".claude/scratch/<F-ID>-missing.md",
                    1,
                ),
            ),
            "version": (
                claude.replace(
                    "prepared at\n  0.19.0",
                    "prepared at\n  0.2.0",
                    1,
                ),
                verify,
            ),
            "stale-prepared-version": (
                claude.replace(
                    "attempt published only `rdocx-opc` and `rdocx-oxml`",
                    "attempt published only `rdocx-opc`",
                    1,
                ),
                verify,
            ),
            "feature": (
                claude.replace("`system-fonts` feature", "`bundled-fonts` feature", 1),
                verify,
            ),
            "package": (
                claude,
                verify.replace(
                    "cargo test -p oxml-layout --no-default-features",
                    "cargo test -p legacy-layout --no-default-features",
                    1,
                ),
            ),
        }
        for name, (mutated_claude, mutated_verify) in mutations.items():
            self.assertNotEqual((mutated_claude, mutated_verify), (claude, verify), name)
            with self.subTest(name=name), self.assertRaises(AssertionError):
                self.assert_agent_facing_repository_claims(
                    claude=mutated_claude,
                    verify=mutated_verify,
                )

    def modern_docx_matrix_rows(self, scope: str | None = None) -> list[dict[str, str]]:
        if scope is None:
            scope = (
                workflow.REPO / "docs/hld/02-scope-and-non-goals.md"
            ).read_text(encoding="utf-8")
        heading = "## Modern DOCX capability matrix"
        self.assertEqual(scope.count(heading), 1)
        section = scope.split(heading, 1)[1].split("\n## ", 1)[0]
        section_lines = section.splitlines()
        table_start = next(
            index
            for index, line in enumerate(section_lines)
            if line.startswith("| Capability ID |")
        )
        lines = []
        for line in section_lines[table_start:]:
            if not line.startswith("|"):
                break
            lines.append(line)
        self.assertGreaterEqual(len(lines), 3)
        header = tuple(cell.strip() for cell in lines[0].strip("|").split("|"))
        self.assertEqual(
            header,
            (
                "Capability ID",
                "Family",
                "Capability or property",
                "Create",
                "Read",
                "Mutate",
                "Remove",
                "Save-reopen",
                "Story",
                "Layout",
                "Render",
                "Determinism",
                "Native",
                "Python",
                "WASM",
                "CLI",
                "Classification",
                "Evidence",
                "Owner",
            ),
        )
        rows = []
        for line in lines[2:]:
            cells = tuple(cell.strip() for cell in line.strip("|").split("|"))
            self.assertEqual(len(cells), len(header), line)
            rows.append(dict(zip(header, cells)))
        return rows

    def test_modern_docx_capability_matrix_has_closed_classifications_and_evidence(
        self,
    ) -> None:
        rows = self.modern_docx_matrix_rows()
        self.assertEqual(len(rows), 85)
        self.assertEqual(
            [row["Capability ID"] for row in rows],
            [f"DOCX-{number:03d}" for number in range(1, 86)],
        )
        self.assertEqual(
            len({(row["Family"], row["Capability or property"]) for row in rows}),
            len(rows),
        )
        allowed_classifications = {
            "complete",
            "partial",
            "preserve-only",
            "unsupported",
            "permanent-non-goal",
        }
        operation_values = {"Y", "P", "PV", "N", "NA"}
        placement_values = {"body", "related", "all", "package", "NA"}
        fidelity_values = {"Y", "P", "N", "NA"}
        binding_values = {"Y", "P", "PV", "B", "N"}
        evidence_prefixes = ("implementation:", "test:", "boundary:", "non-goal:")
        for row in rows:
            capability_id = row["Capability ID"]
            with self.subTest(capability=capability_id):
                self.assertIn(row["Classification"], allowed_classifications)
                for column in ("Create", "Read", "Mutate", "Remove", "Save-reopen"):
                    self.assertIn(row[column], operation_values, column)
                self.assertIn(row["Story"], placement_values)
                for column in ("Layout", "Render", "Determinism"):
                    self.assertIn(row[column], fidelity_values, column)
                for column in ("Native", "Python", "WASM", "CLI"):
                    self.assertIn(row[column], binding_values, column)
                self.assertTrue(row["Family"])
                self.assertTrue(row["Capability or property"])
                self.assertTrue(row["Evidence"].startswith(evidence_prefixes))
                if row["Classification"] == "preserve-only":
                    self.assertEqual(row["Create"], "N")
                    self.assertEqual(row["Read"], "PV")
                    self.assertEqual(row["Owner"], "-")
                    self.assertTrue(row["Evidence"].startswith("boundary:"))
                if row["Classification"] == "permanent-non-goal":
                    self.assertEqual(row["Owner"], "-")
                    self.assertTrue(row["Evidence"].startswith("non-goal:"))
                if row["Classification"] == "complete":
                    for column in (
                        "Create",
                        "Read",
                        "Mutate",
                        "Remove",
                        "Save-reopen",
                        "Layout",
                        "Render",
                        "Determinism",
                    ):
                        self.assertIn(row[column], {"Y", "NA"}, column)
                    for column in ("Native", "Python", "WASM", "CLI"):
                        self.assertIn(row[column], {"Y", "B"}, column)
                if row["Classification"] == "partial":
                    applicable = (
                        row[column]
                        for column in (
                            "Create",
                            "Read",
                            "Mutate",
                            "Remove",
                            "Save-reopen",
                            "Layout",
                            "Render",
                            "Determinism",
                            "Native",
                            "Python",
                            "WASM",
                            "CLI",
                        )
                    )
                    self.assertTrue(any(value in {"P", "PV", "N"} for value in applicable))
                if row["Classification"] == "unsupported":
                    self.assertEqual(row["Create"], "N")

    def test_reopen_local_provider_preserves_completed_prefix_evidence(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            repo = Path(directory)
            scratch = repo / ".claude" / "scratch"
            plan = repo / ".claude" / "plans" / "F-291-design.md"
            plan.parent.mkdir(parents=True)
            plan.write_text("**Status**: approved\n", encoding="utf-8")
            feature = {
                "state": "completed",
                "base": "1" * 40,
                "branch": "work/f-291-codex",
                "head": "a" * 40,
                "integration_commit": "b" * 40,
                "handoff": "consumed",
                "wave": 1,
            }
            data = {
                "schema_version": workflow.SCHEMA_VERSION,
                "phase": "implementation",
                "features": {
                    "F-291": feature,
                    "F-292": {"state": "approved"},
                    "F-294": {"state": "running", "owner": "codex"},
                },
                "wave_plan": [{"features": ["F-291"], "prefix_for": ["F-292"]}],
            }
            args = argparse.Namespace(
                sprint="S99",
                fid="F-291",
                state="approved",
                owner=None,
                clear_owner=True,
                reopen_local_provider=None,
            )
            with patch.object(workflow, "SCRATCH", scratch), patch.object(workflow, "REPO", repo):
                workflow.save("S99", data)
                with self.assertRaises(SystemExit):
                    workflow.cmd_mark_feature(args)
                self.assertEqual(workflow.load("S99")["features"]["F-291"], feature)

                checkpoint = "c" * 40
                args.reopen_local_provider = checkpoint
                plan.write_text("**Status**: completed\n", encoding="utf-8")
                with self.assertRaises(SystemExit):
                    workflow.cmd_mark_feature(args)
                self.assertEqual(workflow.load("S99")["features"]["F-291"], feature)

                plan.write_text("**Status**: approved\n", encoding="utf-8")
                for patch_data, options in (
                    ({"wave_plan": []}, {}),
                    ({"features": {"F-291": feature, "F-292": {"state": "running"}}}, {}),
                    ({"features": {"F-291": feature, "F-292": {"state": "blocked", "branch": "work/f-292-codex"}}}, {}),
                    ({"verifications": [{"scope": "full", "passed": True}]}, {}),
                    ({}, {"owner": "codex"}),
                    ({}, {"handoff": "consumed", "integration_commit": "c" * 40}),
                ):
                    fixture = data | patch_data
                    workflow.save("S99", fixture)
                    with self.assertRaises(SystemExit):
                        workflow.cmd_mark_feature(argparse.Namespace(**(vars(args) | options)))
                    self.assertEqual(workflow.load("S99"), fixture)

                recorded = {
                    checkpoint: "\n".join((
                        ".claude/plans/F-291-design.md",
                        ".claude/reviews/F-291-metadata-pass-7.md",
                        "docs/sprints/CURRENT_SPRINT.md",
                        "docs/sprints/BACKLOG.md",
                    )),
                    f"{checkpoint}:.claude/plans/F-291-design.md": (
                        f"**Status**: approved\nIntegrated provider {feature['integration_commit']}\n"
                    ),
                    f"{checkpoint}:.claude/reviews/F-291-metadata-pass-7.md": (
                        f"{feature['integration_commit']} {feature['head']} 0 defects, 0 smells"
                    ),
                    f"{checkpoint}:docs/sprints/CURRENT_SPRINT.md": "| F-291 | Provider | L | done | - |",
                    f"{checkpoint}:docs/sprints/BACKLOG.md": "| F-291 | Provider | S99 | L | done |",
                    "work/f-291-codex:.claude/handoffs/F-291-ready.md": "\n".join((
                        "**F-ID**: F-291",
                        f"**Base**: {feature['base']}",
                        f"**Head**: {feature['head']}",
                        "**Branch**: work/f-291-codex",
                        "**Checkpoint**: sprint-final-acceptance",
                    )),
                }

                def simulate_git(command, **kwargs):
                    return subprocess.CompletedProcess(command, 0, stdout=recorded.get(command[-1], ""))

                workflow.save("S99", data)
                with patch.object(workflow.subprocess, "run", side_effect=simulate_git) as git:
                    for spoofed in ({"integration_commit": "d" * 40}, {"head": feature["integration_commit"]}):
                        unbound = data | {"features": data["features"] | {"F-291": feature | spoofed}}
                        workflow.save("S99", unbound)
                        with self.assertRaises(SystemExit):
                            workflow.cmd_mark_feature(args)
                        self.assertEqual(workflow.load("S99"), unbound)
                    workflow.save("S99", data)
                    with self.assertRaises(SystemExit):
                        workflow.cmd_mark_feature(argparse.Namespace(**(vars(args) | {"reopen_local_provider": "e" * 40})))
                    self.assertEqual(workflow.load("S99"), data)
                    workflow.cmd_mark_feature(args)
                    git.assert_any_call(
                        ["git", "merge-base", "--is-ancestor", feature["integration_commit"], checkpoint],
                        cwd=repo,
                        check=True,
                        capture_output=True,
                        text=True,
                    )
                reopened = workflow.load("S99")["features"]["F-291"]
                self.assertEqual(reopened["state"], "approved")
                self.assertEqual(reopened["wave"], 1)
                self.assertNotIn("integration_commit", reopened)
                self.assertEqual(
                    reopened["prior_local_providers"][0]["integration_commit"],
                    feature["integration_commit"],
                )
                self.assertEqual(reopened["prior_local_providers"][0]["head"], feature["head"])
                self.assertEqual(reopened["prior_local_providers"][0]["checkpoint_commit"], checkpoint)

    def test_every_incomplete_modern_docx_row_has_one_live_owner(self) -> None:
        rows = self.modern_docx_matrix_rows()
        backlog = (workflow.REPO / "docs/sprints/BACKLOG.md").read_text(
            encoding="utf-8"
        )
        status_rows = {
            match.group("fid"): match.group("status")
            for match in re.finditer(
                r"^\| (?P<fid>F-(?:X\d+|\d+)) \|[^\n]*\| "
                r"(?P<status>pending|in-progress|reviewed|done|archived) \|$",
                backlog,
                re.MULTILINE,
            )
        }
        incomplete = {"partial", "unsupported"}
        expected_owners = {
            f"F-{number:03d}"
            for number in range(244, 313)
            if number
            not in {
                244,
                245,
                246,
                247,
                248,
                249,
                250,
                251,
                252,
                253,
                254,
                255,
                256,
                257,
                258,
                259,
                260,
                261,
                262,
                263,
                # F-264 and F-265 delivered the authoring columns of DOCX-030
                # and DOCX-032 in S74 and handed the remaining layout and
                # render work to F-311 and F-312, so neither owns a row now.
                264,
                265,
                # F-269 delivered the section page semantics of DOCX-036 in
                # S74 and handed the row's remaining note policy to F-274, so
                # it no longer owns an incomplete row.
                269,
                # F-275 delivered range authoring in S89. Remaining
                # annotation capability ownership stays with F-293.
                275,
                # F-276 closes the native block fragment dependency row.
                276,
                # F-277 closes the native modeled glossary lifecycle row.
                277,
                # F-267 completed the table style and conditional formatting
                # authoring of DOCX-034 in S74 and handed the row's remaining
                # conditional row geometry to F-268, so it no longer owns an
                # incomplete row.
                267,
                # F-268 closed DOCX-035 to complete in S74 once F-268b placed
                # and wrapped the float, so the parent no longer owns an
                # incomplete row.
                268,
                # F-266 closed DOCX-033 to complete in S74 once F-266c landed
                # the character grid and the vertical text projection, so the
                # parent no longer owns an incomplete row. The row's remaining
                # fallbacks are recorded in its evidence cell rather than held
                # open by an owner.
                266,
                # F-270 closed DOCX-007 and DOCX-037 to complete in S74, so it
                # no longer owns an incomplete row.
                270,
                # F-271 closed DOCX-038 with rich editing in all header and
                # footer variants in S86.
                271,
                # F-272 closed DOCX-039 with rich footnote authoring, so it
                # no longer owns an incomplete row.
                272,
                # F-273 closed DOCX-040 with rich endnote authoring, so it
                # no longer owns an incomplete row.
                273,
                # F-274 completed DOCX-036 note policy and DOCX-041, so it
                # no longer owns an incomplete row.
                274,
                # F-278 completes checked field construction in DOCX-045.
                # Rendering and execution belong to separate capabilities.
                278,
                # F-279 completes modeled all-story pagination materialization.
                # Opaque, unsupported and ambiguous source caches stay preserved.
                279,
                # F-280 completes source-qualified captions, SEQ and REF.
                # Unqualified source graphs retain caches with diagnostics.
                280,
                # F-281 completes generated indexes, figures and authorities.
                # Unmeasured collation owners retain their complete caches.
                281,
                # F-283 and F-284 completed navigation and template grammar.
                # F-X259 repairs their reviewed consistency defects without
                # leaving completed stories as active capability owners.
                283,
                284,
                # F-285 completes DOCX-052 rich and plain content-control
                # shells. Typed payloads stay with F-286 and DOCX-053.
                285,
                # F-286 delivers the ten bounded typed controls with accepted
                # native differences. F-287 delivers package stores and the
                # absolute-child-path binding subset, not store deletion.
                286,
                287,
                # F-282 delivers the bounded native foundation in S90.
                # F-X192 owns the remaining DOCX-049 catalogue in S91.
                282,
                # F-288 completes DOCX-055 additive field creation.
                # Removal, Word evaluation, and the final union stay outside that row.
                288,
                # F-289 completes DOCX-056. The row owner is complete, so it is
                # not a live incomplete owner.
                289,
                # F-290 completes the bounded DOCX-057 package operation.
                # The integrated union stays outside this row.
                290,
                # F-291 supplies the checked DOCX-058 lifecycle and reversible
                # full-grid insertion. Final qualification remains in its plan.
                291,
                # F-292 supplies the checked DOCX-059 property revisions and
                # DOCX-042 paired move ranges. Final qualification remains in its plan.
                292,
                # F-293 supplies DOCX-060 modern comments and metadata. Final
                # qualification remains in its plan.
                293,
                # These S99 rows describe reviewed implementation. The plans
                # retain final integrated qualification.
                294,
                295,
                296,
                # F-297 delivers the styled picture authoring provider.
                # Final Word and package evidence remains in its approved plan.
                297,
                # F-298 delivers checked insertion and projection for Word drawings.
                298,
                # F-299 delivers modeled compatibility writing for Word drawings.
                299,
                # F-300 delivers checked chart and workbook authoring.
                300,
                # F-301 delivers checked SmartArt authoring and node edits.
                301,
                # F-302 delivers inert attachment and alternative-format authoring.
                302,
                # F-303 delivers composed drawing layout. F-X595 owns the
                # remaining floating picture placement cases in DOCX-070.
                303,
            }
        } | {"F-X192", "F-X595"}
        self.assertEqual(
            {row["Owner"] for row in rows if row["Owner"] != "-"},
            expected_owners,
        )
        for row in rows:
            capability_id = row["Capability ID"]
            owner = row["Owner"]
            with self.subTest(capability=capability_id):
                if row["Classification"] in incomplete:
                    self.assertRegex(owner, r"^F-(?:X)?\d{3}$")
                    self.assertIn(owner, status_rows)
                    self.assertIn(status_rows[owner], {"pending", "in-progress"})
                    if row["Evidence"].startswith("boundary:F-"):
                        self.assertEqual(row["Evidence"], f"boundary:{owner}")
                else:
                    self.assertEqual(owner, "-")

    def test_m23_m24_roadmap_has_no_duplicate_or_dangling_story(self) -> None:
        backlog = (
            workflow.REPO / "docs/hld/14-development-backlog.md"
        ).read_text(encoding="utf-8")
        sprint_plan = (workflow.REPO / "docs/sprints/SPRINT_PLAN.md").read_text(
            encoding="utf-8"
        )
        headings = re.findall(
            r"^### (F-(?:X\d+|\d{3}[a-z]?)),", backlog, re.MULTILINE
        )
        self.assertEqual(len(headings), len(set(headings)))
        all_stories = set(headings)
        audited = {f"F-{number:03d}" for number in range(240, 311)}
        self.assertLessEqual(audited, all_stories)

        placements: dict[str, list[tuple[tuple[int, ...], str, str]]] = {
            fid: [] for fid in audited
        }
        sprint_markers = list(
            re.finditer(r"^#### Sprint S(\d+(?:\.\d+)?),", sprint_plan, re.MULTILINE)
        )
        self.assertTrue(sprint_markers)
        for index, marker in enumerate(sprint_markers):
            end = (
                sprint_markers[index + 1].start()
                if index + 1 < len(sprint_markers)
                else len(sprint_plan)
            )
            section = sprint_plan[marker.start() : end]
            row_pattern = r"^\| (F-\d{3}) \| ([^|]+?) \| ([SML]) \|$"
            if "| F-ID | Title | Size | Delivery status |" in section:
                row_pattern = row_pattern.removesuffix("$") + r" [^|\n]+ \|$"
            for fid, title, size in re.findall(row_pattern, section, re.MULTILINE):
                if fid in placements:
                    sprint = tuple(int(part) for part in marker.group(1).split("."))
                    placements[fid].append((sprint, title.strip(), size))
        self.assertTrue(all(value for value in placements.values()))
        self.assertTrue(all(len(value) == 1 for value in placements.values()))
        self.assertEqual(
            {sprint for value in placements.values() for sprint, _, _ in value},
            {(number,) for number in set(range(70, 75)) | {86, 89, 90} | set(range(99, 102))}
            | {(95, 2), (95, 3), (95, 4)},
        )

        backlog_rows: dict[str, list[tuple[tuple[int, ...], str, str, str]]] = {
            fid: [] for fid in audited
        }
        sprint_backlog = (workflow.REPO / "docs/sprints/BACKLOG.md").read_text(
            encoding="utf-8"
        )
        for fid, title, sprint, size, status in re.findall(
            r"^\| (F-\d{3}) \| ([^|]+?) \| S(\d+(?:\.\d+)?) \| ([SML]) \| "
            r"(pending|in-progress|reviewed|done|archived) \|$",
            sprint_backlog,
            re.MULTILINE,
        ):
            if fid in backlog_rows:
                sprint_number = tuple(int(part) for part in sprint.split("."))
                backlog_rows[fid].append((sprint_number, title.strip(), size, status))
        self.assertTrue(all(len(value) == 1 for value in backlog_rows.values()))
        hld_rows = {
            fid: (title.strip(), size)
            for fid, title, size in re.findall(
                r"^### (F-\d{3}), (.+?) \(([SML])\)$", backlog, re.MULTILINE
            )
            if fid in audited
        }
        self.assertEqual(set(hld_rows), audited)
        for fid in audited:
            sprint, title, size = placements[fid][0]
            backlog_sprint, backlog_title, backlog_size, status = backlog_rows[fid][0]
            self.assertEqual((backlog_sprint, backlog_title, backlog_size), (sprint, title, size))
            self.assertEqual(hld_rows[fid], (title, size))
            self.assertNotEqual(status, "archived")

        dependencies: dict[str, set[str]] = {}
        for fid in audited:
            start = backlog.index(f"### {fid},")
            next_heading = backlog.find("\n### F-", start + 1)
            block = backlog[start : next_heading if next_heading != -1 else len(backlog)]
            match = re.search(r"\*\*Depends on\*\*: (.+?)\.\n", block, re.DOTALL)
            dependency_text = match.group(1) if match else ""
            expanded: set[str] = set()
            for first, last in re.findall(
                r"F-(\d{3}) through F-(\d{3})", dependency_text
            ):
                self.assertLessEqual(first, last)
                expanded.update(
                    f"F-{number:03d}" for number in range(int(first), int(last) + 1)
                )
            without_ranges = re.sub(
                r"F-\d{3} through F-\d{3}", "", dependency_text
            )
            expanded.update(re.findall(r"F-(?:X\d+|\d{3})", without_ranges))
            self.assertLessEqual(expanded, all_stories, fid)
            dependencies[fid] = expanded
            sprint = placements[fid][0][0]
            for dependency in expanded & audited:
                self.assertLessEqual(
                    placements[dependency][0][0], sprint, (fid, dependency)
                )

        visiting: set[str] = set()
        visited: set[str] = set()

        def visit(fid: str) -> None:
            self.assertNotIn(fid, visiting, f"dependency cycle at {fid}")
            if fid in visited:
                return
            visiting.add(fid)
            for dependency in dependencies[fid] & audited:
                visit(dependency)
            visiting.remove(fid)
            visited.add(fid)

        for fid in sorted(audited):
            visit(fid)
        self.assertEqual(visited, audited)

    def test_private_corpus_summary_contains_no_private_identity(self) -> None:
        testing = (
            workflow.REPO / "docs/hld/12-testing-strategy.md"
        ).read_text(encoding="utf-8")
        heading = "## The private from-scratch DOCX conformance corpus"
        section = testing.split(heading, 1)[1].split("\n## ", 1)[0]
        aliases = re.findall(r"^\| (P[1-5]) \| (.+) \|$", section, re.MULTILINE)
        self.assertEqual([alias for alias, _ in aliases], ["P1", "P2", "P3", "P4", "P5"])
        summary = "\n".join(value for _, value in aliases)
        forbidden = (
            r"[A-Fa-f0-9]{32,}",
            r"https?://",
            r"[\w.+-]+@[\w.-]+",
            r"<\/?[A-Za-z][^>]*>",
            r"(?i)\.docx\b|reference[-_ ]?0?[1-5]\b|sha-?256|digest",
        )
        for pattern in forbidden:
            self.assertIsNone(re.search(pattern, summary), pattern)
        tracked_private = subprocess.run(
            ("git", "ls-files", "--", "corpus/private-docx"),
            cwd=workflow.REPO,
            capture_output=True,
            text=True,
            check=True,
        ).stdout.strip()
        self.assertEqual(tracked_private, "")
        tracked_docx = subprocess.run(
            ("git", "ls-files", "--", "*.docx", "*.DOCX"),
            cwd=workflow.REPO,
            capture_output=True,
            text=True,
            check=True,
        ).stdout.strip()
        self.assertEqual(tracked_docx, "")

    def test_modern_docx_matrix_covers_public_facade_and_modeled_property_families(
        self,
    ) -> None:
        rows = self.modern_docx_matrix_rows()
        matrix_families = {row["Family"] for row in rows}
        expected_families = {
            "package",
            "properties",
            "theme-font",
            "styles",
            "numbering",
            "sections",
            "stories",
            "tables",
            "paragraph",
            "run",
            "fields",
            "forms",
            "collaboration",
            "drawing",
            "extensions",
            "accessibility",
            "conformance",
            "operations",
        }
        self.assertEqual(matrix_families, expected_families)

        oxml_family = {
            "borders": "paragraph",
            "comments": "collaboration",
            "comments_extended": "collaboration",
            "content_control": "forms",
            "document": "sections",
            "drawing": "drawing",
            "footnotes": "stories",
            "font_table": "theme-font",
            "glossary": "stories",
            "header_footer": "stories",
            "math": "run",
            "numbering": "numbering",
            "paragraph_properties": "paragraph",
            "placeholder": "fields",
            "properties": "properties",
            "revision": "collaboration",
            "ruby": "paragraph",
            "run_properties": "run",
            "settings": "properties",
            "web_settings": "properties",
            "styles": "styles",
            "table": "tables",
            "text": "run",
            "theme": "theme-font",
        }
        oxml_dir = workflow.REPO / "crates/rdocx-oxml/src"
        modeled_modules = {
            path.stem
            for path in oxml_dir.glob("*.rs")
            if path.stem not in {"lib", "namespace", "shared"}
        }
        self.assertEqual(modeled_modules, set(oxml_family))
        self.assertLessEqual(set(oxml_family.values()), matrix_families)

        facade_family = {
            "bibliography": "fields",
            "building_block": "stories",
            "comments": "collaboration",
            "comparison": "collaboration",
            "content_control": "forms",
            "document": "package",
            "embedded": "extensions",
            "epub": "operations",
            "error": "operations",
            "field": "fields",
            "html": "operations",
            "math": "run",
            "odt": "operations",
            "oxml_chart": "drawing",
            "oxml_core": "operations",
            "oxml_drawing": "theme-font",
            "oxml_opc": "package",
            "oxml_pdf": "operations",
            "paragraph": "paragraph",
            "rdocx_layout": "operations",
            "rdocx_oxml": "run",
            "redaction": "operations",
            "revision": "collaboration",
            "rtf": "operations",
            "run": "run",
            "style": "styles",
            "svg": "drawing",
            "table": "tables",
            "template": "stories",
        }
        facade = (workflow.REPO / "crates/rdocx/src/lib.rs").read_text(
            encoding="utf-8"
        )
        exported_modules = set(re.findall(r"^pub use ([a-z0-9_]+)::", facade, re.MULTILINE))
        exported_modules.update(re.findall(r"^pub mod ([a-z0-9_]+);", facade, re.MULTILINE))
        self.assertEqual(exported_modules, set(facade_family))
        self.assertLessEqual(set(facade_family.values()), matrix_families)
        for binding in (
            "crates/rdocx-py/src/document.rs",
            "crates/rdocx-wasm/src/lib.rs",
            "crates/rdocx-cli/src/main.rs",
        ):
            self.assertTrue((workflow.REPO / binding).is_file(), binding)


    def test_presentation_fidelity_uses_exact_linux_oracle(self) -> None:
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(
            encoding="utf-8"
        )
        job = self.yaml_block(ci, "  presentation-fidelity:")
        self.assertIn("runs-on: ubuntu-24.04", job)
        libreoffice = self.yaml_step(
            job, "Install pinned LibreOffice 26.2.5.2"
        )
        self.assertEqual(
            self.yaml_direct_lines(libreoffice, 8),
            ("run: python3 scripts/install_pinned_libreoffice.py",),
        )
        poppler = self.yaml_step(job, "Install pinned Poppler 26.01.0")
        harness = self.yaml_step(
            job, "Run all-slide SSIM trend and completeness gate"
        )
        self.assertLess(job.index(libreoffice), job.index(harness))
        self.assertLess(job.index(poppler), job.index(harness))
        self.assertNotIn("brew install --cask libreoffice", job)

    def assert_f295_provider_ci(self, ci):
        native = self.yaml_step(self.yaml_block(ci, "  test:"), "Collect exact F295 Native LOCAL members")
        self.assertEqual(self.yaml_direct_lines(self.yaml_block(native, "        env:"), 10), ('RUST_MIN_STACK: "8388608"',))
        self.assertIn("f295_cargo_members('native')", native)
        self.assertNotIn("continue-on-error", native)
        self.assert_no_success_short_circuit(self.yaml_run_lines(native))
        workspace = self.yaml_step(self.yaml_block(ci, "  test:"), "Run full workspace suite")
        self.assertIn("f295_cargo_members('native-workspace', sys.argv[1:])", workspace)
        self.assertIn("cargo test --workspace --all-features", workspace)
        self.assertIn("--message-format=json -- --color never", workspace)
        self.assert_no_success_short_circuit(self.yaml_run_lines(workspace))
        self.assertLess(ci.index(native), ci.index(workspace))
        retained = self.yaml_step(self.yaml_block(ci, "  test:"), "Retain F295 Native workspace diagnostics")
        self.assertIn("if: always()", retained)
        self.assertIn("actions/upload-artifact@ea165f8d65b6e75b540449e92b4886f43607fa02", retained)
        self.assertIn("if-no-files-found: warn", retained)
        self.assertIn("retention-days: 14", retained)
        for name in ("*.json", "*.stdout", "*.stderr"):
            self.assertIn("${{ runner.temp }}/f295-native-workspace/" + name, retained)
        self.assertIn("${{ runner.temp }}/f295-native/*.json", retained)
        self.assertNotIn("continue-on-error", retained)
        self.assertLess(ci.index(workspace), ci.index(retained))
        job = self.yaml_block(ci, "  python-bindings:")
        binding = self.yaml_step(job, "Run exact F295 embedded Word LOCAL members")
        self.assertIn("if: matrix.package.distribution == 'rdocx'", binding)
        self.assertIn("f295_cargo_members('binding')", binding)
        self.assertIn('RUST_MIN_STACK: "8388608"', binding)
        self.assertNotIn("continue-on-error", binding)
        self.assert_no_success_short_circuit(self.yaml_run_lines(binding))
        self.assertLess(job.index(binding), job.index("- name: Build Python extension"))
        full = self.yaml_step(job, "Run full Python binding suite")
        self.assertIn('-m "not f295_final_growth and not s961_same_input"', full)
        self.assertIn('--junitxml', full)
        installed = self.yaml_step(job, "Require exact F295 installed PPT LOCAL outcomes")
        self.assertIn("if: matrix.package.distribution == 'rpptx'", installed)
        self.assertEqual(
            self.yaml_run_lines(installed),
            (
                "python3 -c \"from scripts.test_sprint_workflow import f295_installed_members; "
                "f295_installed_members('${{ runner.temp }}/rpptx-binding-tests.xml')\"",
            ),
        )
        self.assertNotIn("continue-on-error", installed)
        self.assert_no_success_short_circuit(self.yaml_run_lines(installed))
        self.assertLess(job.index(full), job.index(installed))
        for step in (native, binding, full, installed):
            self.assertNotIn("--runxfail", step, "LOCAL CI does not select final clocks")
        for family in ("rdocx-py", "rpptx-py"):
            config = tomllib.loads((workflow.REPO / "crates" / family / "pyproject.toml").read_text())
            self.assertTrue(any(value.startswith("f295_final_growth:") for value in config["tool"]["pytest"]["ini_options"]["markers"]))

    def test_f295_finite_provider_selection_is_complete_and_fail_closed(self):
        self.assertEqual(sum(map(len, F295_LOCAL_NATIVE.values())), 25)
        self.assertEqual(sum(map(len, F295_LOCAL_BINDING.values())), 4)
        self.assertEqual(len(F295_LOCAL_INSTALLED), 2)
        expected = [name for names in (*F295_LOCAL_NATIVE.values(), *F295_LOCAL_BINDING.values()) for name in names] + list(F295_LOCAL_INSTALLED)
        self.assertEqual(len(expected), len(set(expected)))
        # Labelled synthetic schema fixtures, not observed children or work passes.
        rows = [dict(name=name, actual_exit=0, skipped=False, one_pass_summary=True, producer_exit=0, producer_pid=1, child_pid=2, artifact_sha256="a" * 64, source_sha256="b" * 64, argv=["synthetic-member", name, "--exact"], stdout_sha256="c" * 64, stderr_sha256="d" * 64, synthetic_unit_only=True) for name in expected]
        f295_validate_selected_outcomes(expected, rows)
        for altered in (rows[:-1], rows + [rows[0]], [dict(row, name="missing-member") if index == 0 else row for index, row in enumerate(rows)]):
            with self.assertRaises(ValueError): f295_validate_selected_outcomes(expected, altered)
        for key, value in (("actual_exit", 101), ("skipped", True), ("one_pass_summary", False), ("producer_exit", 101), ("producer_pid", None), ("child_pid", None), ("source_sha256", None), ("artifact_sha256", None), ("argv", []), ("stdout_sha256", None), ("stderr_sha256", None)):
            changed = copy.deepcopy(rows); changed[0][key] = value
            with self.subTest(field=key), self.assertRaises(ValueError): f295_validate_selected_outcomes(expected, changed)
        # Labelled source-bound libtest transcript mutations, never actual runtime rows.
        selected_native = [name for names in F295_LOCAL_NATIVE.values() for name in names]
        transcript = "".join("test " + name + " ... ok\n" for name in selected_native)
        f295_workspace_outcomes(selected_native, transcript, rows[0])
        for changed in (transcript.replace(" ... ok", " ... ignored", 1), transcript.replace(" ... ok", " ... FAILED", 1), "\n".join(transcript.splitlines()[1:]), transcript + transcript.splitlines()[0] + "\n"):
            with self.subTest(workspace_mutation=changed[:120]), self.assertRaises(ValueError):
                f295_workspace_outcomes(selected_native, changed, rows[0])
        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assert_f295_provider_ci(ci)
        retained = self.yaml_step(self.yaml_block(ci, "  test:"), "Retain F295 Native workspace diagnostics")
        for changed in ("", retained.replace("if: always()", "if: failure()"), retained.replace("f295-native-workspace/*.stdout", "f295-native-workspace/not-stdout"), retained.replace("f295-native-workspace/*.stderr", "f295-native-workspace/not-stderr"), retained.replace("f295-native-workspace/*.json", "f295-native-workspace/not-json")):
            with self.subTest(retention_mutation=changed), self.assertRaises(AssertionError):
                self.assert_f295_provider_ci(ci.replace(retained, changed, 1))
        mutations = (
            ("Collect exact F295 Native LOCAL members", "Removed F295 Native membership"),
            ('Collect exact F295 Native LOCAL members\n        env:\n          RUST_MIN_STACK: "8388608"\n', "Collect exact F295 Native LOCAL members\n"),
            ("f295_cargo_members('binding')", "f295_cargo_members('native')"),
            ('-m "not f295_final_growth and not s961_same_input"', '-m "f295_final_growth and not s961_same_input"'),
            ("f295_installed_members", "print"),
            ("f295_installed_members('${{ runner.temp }}/rpptx-binding-tests.xml')", "print('${{ runner.temp }}/rpptx-binding-tests.xml')"),
            ("f295_cargo_members('native-workspace', sys.argv[1:])", "print(sys.argv[1:])"),
            ("Run exact F295 embedded Word LOCAL members\n", "Run exact F295 embedded Word LOCAL members\n        continue-on-error: true\n"),
        )
        for old, new in mutations:
            self.assertIn(old, ci)
            with self.subTest(mutation=old), self.assertRaises(AssertionError): self.assert_f295_provider_ci(ci.replace(old, new, 1))
        original = [dict(nodeid=name, phase="call", outcome="passed", source_sha256="synthetic-source", artifact_sha256="synthetic-artifact") for name in ("word/example", "ppt/example", "word/audit", "ppt/audit")]
        keys = [row["nodeid"] for row in original]
        f295_validate_final_growth_members(keys, original)
        # A complete raw failing outcome stays a failure, not a missing member.
        failed = copy.deepcopy(original); failed[0]["outcome"] = "failed"
        f295_validate_final_growth_members(keys, failed)
        for altered in (original[:-1], original + [original[0]], [dict(row, outcome="skipped") for row in original]):
            with self.assertRaises(ValueError): f295_validate_final_growth_members(keys, altered)

    def test_f295_catalogue_manifest_preserves_original_rows(self):
        import ast
        for family, carrier in (("word", "crates/rdocx-py/tests/test_core.py"), ("ppt", "crates/rpptx-py/tests/test_documented_examples.py")):
            text = (workflow.REPO / carrier).read_text()
            keys = f295_catalogue_contract(family, text)
            self.assertEqual(len(keys), 252 if family == "word" else 248)
            prefix = "_f295_" + family + "_"
            for old, new in ((prefix + "CALLS = 3", prefix + "CALLS = 4"), (prefix + "time.perf_counter()", prefix + "time.monotonic()"), ("test_f295_original_" + family + "_surface_audit", "removed_original_audit")):
                self.assertIn(old, text)
                with self.subTest(family=family, mutation=old), self.assertRaises(ValueError): f295_catalogue_contract(family, text.replace(old, new, 1))
        word = (workflow.REPO / "crates/rdocx-py/tests/test_core.py").read_text()
        tree = ast.parse(word)
        custody = next(node.value for node in tree.body if isinstance(node, ast.Assign) and any(isinstance(target, ast.Name) and target.id == "_F295_ORIGINAL_ISSUE_CUSTODY" for target in node.targets))
        issues = ast.literal_eval(custody)
        self.assertEqual(list(issues), [378, 389, 398, 403, 407, 437, 445, 446])
        for issue, row in issues.items():
            self.assertTrue(row["original_gate"] and row["unreduced_subject"] and row["existing_tracked_carriers"])
            for source in row["source"]:
                self.assertEqual(hashlib.sha256(source["source"].encode()).hexdigest(), source["sha256"])
                if source["kind"] == "python": ast.parse(source["source"])
        issue389 = issues[389]["final_numeric_destination"]
        self.assertEqual([row["family"] for row in issue389], ["rpptx", "rdocx"])
        self.assertEqual(sum(len(row["logical_keys"]) for row in issue389), 7)
        self.assertEqual(len({key for row in issue389 for key in row["logical_keys"]}), 7)
        self.assertIn("F294", issues[446]["original_gate"])




class DocxAuthoringConformanceTests(unittest.TestCase):
    def test_public_harness_is_wired_to_ci_and_private_artifacts_stay_ignored(
        self,
    ) -> None:
        script = workflow.REPO / "scripts/docx_authoring_conformance.py"
        self.assertTrue(script.is_file(), "missing DOCX authoring conformance harness")

        ci = (workflow.REPO / ".github/workflows/ci.yml").read_text(encoding="utf-8")
        self.assertEqual(
            ci.count("python3 scripts/docx_authoring_conformance.py --public"),
            1,
        )

        tracked = subprocess.run(
            (
                "git",
                "ls-files",
                "--",
                "corpus/private-docx",
                "*.docx",
                "*.DOCX",
            ),
            cwd=workflow.REPO,
            capture_output=True,
            text=True,
            check=True,
        ).stdout.strip()
        self.assertEqual(tracked, "")

    def test_authoring_harness_self_tests_privacy_and_mode_failures(self) -> None:
        completed = subprocess.run(
            ("python3", "scripts/docx_authoring_conformance.py", "--self-test"),
            cwd=workflow.REPO,
            capture_output=True,
            text=True,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)


class CompatibilityReportTests(unittest.TestCase):
    def test_owner_executor_exists_and_rejects_unadmitted_configuration(self) -> None:
        with self.assertRaisesRegex(ValueError, "admitted"):
            workflow.compatibility_execute({"status": "pending"})

    def test_clean_git_source_admission_checks_actual_tree_and_working_bytes(self) -> None:
        repository = self.root / "clean-source"
        repository.mkdir()
        def git(*args):
            return subprocess.check_output(["git", "--no-optional-locks", *args], cwd=repository).decode().strip()
        git("init", "-q")
        (repository / "provider.py").write_text("VALUE = 1\n")
        git("add", "provider.py")
        git("-c", "user.name=Unit", "-c", "user.email=unit@example.invalid", "commit", "-qm", "unit")
        manifest = {"provider.py": {"sha256": hashlib.sha256((repository / "provider.py").read_bytes()).hexdigest(), "mode": 420, "size": 10}}
        self.source = self.artifact("clean-source.json", manifest)
        provenance = {"source_kind": "git", "dirty": False, "source_root": str(repository),
                      "base": git("rev-parse", "HEAD"), "head": git("rev-parse", "HEAD"),
                      "tree": git("rev-parse", "HEAD^{tree}"),
                      "index_sha256": hashlib.sha256(subprocess.check_output(["git", "--no-optional-locks", "ls-files", "--stage", "-z"], cwd=repository)).hexdigest(),
                      "source_manifest": self.source, "evidence": [self.evidence]}
        self.packet["provenance"] = self.artifact("provenance.json", provenance)
        self.assertIsNone(workflow.compatibility_report(self.packet)["full_acceptance_percent"])
        for field, value in (("dirty", True), ("tree", "0" * 40), ("head", "0" * 40), ("index_sha256", "0" * 64)):
            with self.subTest(field=field):
                self.packet["provenance"] = self.artifact("provenance.json", dict(provenance, **{field: value}))
                with self.assertRaises(ValueError):
                    workflow.compatibility_report(self.packet)
        self.packet["provenance"] = self.artifact("provenance.json", provenance)
        (repository / "provider.py").write_text("VALUE = 2\n")
        with self.assertRaises(ValueError):
            workflow.compatibility_report(self.packet)
        git("update-index", "--assume-unchanged", "provider.py")
        self.assertEqual(git("status", "--porcelain"), "")
        with self.assertRaisesRegex(ValueError, "working bytes or mode"):
            workflow.compatibility_report(self.packet)
        (repository / "provider.py").write_text("VALUE = 1\n")
        git("config", "core.filemode", "false")
        (repository / "provider.py").chmod(0o755)
        self.assertEqual(git("status", "--porcelain"), "")
        with self.assertRaisesRegex(ValueError, "working bytes or mode"):
            workflow.compatibility_report(self.packet)

    def test_owner_ci_keeps_literal_steps_and_debug_optimized_hosted_suites(self) -> None:
        text = (workflow.REPO / ".github/workflows/ci.yml").read_text()
        self.assertIn("  owner-compatibility:", text)
        job = text.split("  owner-compatibility:", 1)[1].split("\n  semver-linux:", 1)[0]
        self.assertNotIn("uses:", job)
        self.assertIn("workflow_dispatch", job)
        self.assertIn("github.actor == 'mantissaman'", job)
        self.assertIn("github.triggering_actor == 'mantissaman'", job)
        self.assertIn("compatibility-execute", job)
        binding = text.split("  python-bindings:", 1)[1].split("\n  wasm:", 1)[0]
        self.assertIn('CARGO_PROFILE_DEV_OPT_LEVEL: "2"', binding)
        self.assertIn('CARGO_PROFILE_DEV_DEBUG_ASSERTIONS: "true"', binding)
        self.assertIn('CARGO_PROFILE_DEV_OVERFLOW_CHECKS: "true"', binding)
        self.assertIn('maturin develop --locked', binding)
        self.assertNotIn('maturin develop --release', binding)

    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.records = []
        for family, allocation in (("W", {"BASE": 17, "XML": 5, "LIFE": 7, "AREA": 20}),
                                   ("P", {"BASE": 7, "XML": 9, "LIFE": 9, "AREA": 26})):
            for area, count in allocation.items():
                self.records.extend({"id": f"{family}-{area}-{i:02}", "family": family,
                                     "area": area, "script_sha256": "1" * 64}
                                    for i in range(1, count + 1))
        manifest = self.artifact("manifest.json", {"records": self.records})
        bodies = self.artifact("bodies.json", {"unit_test_only": True})
        self.enterContext(patch.object(workflow, "COMPATIBILITY_MANIFEST_SHA", manifest["sha256"]))
        self.enterContext(patch.object(workflow, "COMPATIBILITY_BODY_SHA", bodies["sha256"]))
        self.evidence = self.artifact("evidence.json", {"unit_test_only": True})
        self.attempts = [dict(row, attempt_number=1, exit_code=0, timed_out=False, evidence=[self.evidence])
                         for row in self.records]
        self.source = self.artifact("source.json", {"tracked-file": {"mode": "100644", "sha256": "2" * 64}})
        provenance = self.artifact("provenance.json", {
            "source_kind": "working-copy", "dirty": True, "base": "3" * 40,
            "head": "4" * 40, "index_sha256": "5" * 64,
            "source_manifest": self.source, "evidence": [self.evidence]})
        dependencies = {"F-X211a", "F-X211b", "F-X211d", "F-X215", "F-X217", "F-X218", "F-X220"}
        dependencies.update(f"F-X{number}" for number in range(200, 211))
        self.packet = {"manifest": manifest, "body_manifest": bodies,
                       "attempts": self.artifact("attempts.json", self.attempts),
                       "provenance": provenance,
                       "dependencies": {name: self.evidence for name in dependencies}}

    def artifact(self, name: str, value: object) -> dict:
        path = self.root / name
        raw = json.dumps(value, sort_keys=True).encode()
        path.write_bytes(raw)
        return {"path": str(path), "sha256": hashlib.sha256(raw).hexdigest()}

    def unit_execution_config(self) -> dict:
        """A synthetic protocol fixture. Never a product or native acceptance."""
        source = self.root / "unit-source"
        (source / "crates/unit/src").mkdir(parents=True)
        provider = source / "crates/unit/src/lib.rs"
        provider.write_text("// unit only\n")
        def git(*args):
            return subprocess.check_output(["git", "--no-optional-locks", *args], cwd=source)
        git("init", "-q"); git("add", ".")
        git("-c", "user.name=Unit", "-c", "user.email=unit@example.invalid", "commit", "-qm", "unit")
        current = workflow.compatibility_git_source(source)
        captured = self.artifact("unit-source-map.json", current["files"])
        frozen = self.root / "unit-frozen"
        (frozen / "scripts").mkdir(parents=True)
        (frozen / "support.py").write_text("TOKEN = 'unit-only'\n")
        def ref(path):
            return {"path": str(path), "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}
        records, closure = [], []
        for row in self.records:
            name = f"scripts/{row['id']}.py"
            path = frozen / name
            path.write_text("from support import *\nassert TOKEN == 'unit-only'\n")
            records.append(dict(row, script_path=name, script_sha256=ref(path)["sha256"]))
            closure.append({"path": name, "sha256": ref(path)["sha256"]})
        replacements = {}
        for i, name in enumerate(("fixtures/native-notes.pptx", "fixtures/transition-sound.pptx")):
            replacement = self.root / f"unit-revision-{i}"
            replacement.write_bytes(b"unit-only fixture revision")
            original = str(i) * 64
            replacements[name] = {"original_sha256": original, "replacement": ref(replacement)}
            closure.append({"path": name, "sha256": original})
        manifest = frozen / "manifest.json"
        manifest.write_text(json.dumps({"records": records, "support_sha256": ref(frozen / "support.py")["sha256"]}))
        bodies = frozen / "body-manifest.json"; bodies.write_text('{"unit_test_only":true}')
        freeze = frozen / "freeze-receipt.json"; freeze.write_text(json.dumps({"files": closure}))
        self.enterContext(patch.object(workflow, "COMPATIBILITY_MANIFEST_SHA", ref(manifest)["sha256"]))
        self.enterContext(patch.object(workflow, "COMPATIBILITY_BODY_SHA", ref(bodies)["sha256"]))
        self.enterContext(patch.object(workflow, "COMPATIBILITY_FREEZE_SHA", ref(freeze)["sha256"]))
        python = str(Path(sys.executable).resolve())
        probes = {family: {"module": str(provider), "version": "unit-only", "files": {str(provider): ref(provider)["sha256"]}}
                  for family in ("W", "P")}
        build = self.artifact("unit-build-provenance.json", {"status": "admitted", "current_source_manifest_sha256": captured["sha256"],
                              "build_source_capture": self.artifact("unit-build-capture.json", {"files": current["files"]}),
                              "products": {"rdocx": self.evidence, "rpptx": self.evidence},
                              "installed_probes_sha256": hashlib.sha256(json.dumps(probes, sort_keys=True).encode()).hexdigest()})
        identity = {"GITHUB_REPOSITORY": "tensorbee/rdocx", "GITHUB_REPOSITORY_ID": "unit-only",
                    "GITHUB_ACTOR": "mantissaman", "GITHUB_TRIGGERING_ACTOR": "mantissaman", "GITHUB_EVENT_NAME": "workflow_dispatch",
                    "GITHUB_REF": "refs/heads/unit", "GITHUB_SHA": current["head"],
                    "GITHUB_WORKFLOW_REF": "tensorbee/rdocx/.github/workflows/ci.yml@refs/heads/unit",
                    "GITHUB_WORKFLOW_SHA": current["head"], "GITHUB_RUN_ID": "12345", "GITHUB_RUN_ATTEMPT": "1", "GITHUB_JOB": "owner-compatibility"}
        self.enterContext(patch.dict(os.environ, identity))
        real = subprocess.check_output
        def output(argv, *args, **kwargs):
            if argv[0] == python and "-c" in argv:
                return json.dumps(probes["W" if argv[-1] == "rdocx" else "P"]).encode()
            return real(argv, *args, **kwargs)
        self.enterContext(patch.object(workflow.subprocess, "check_output", side_effect=output))
        return {"status": "admitted", "source_root": str(source), **{key: current[key] for key in ("head", "tree", "index_sha256")},
                "github_identity": {key: value for key, value in identity.items() if key not in ("GITHUB_RUN_ID", "GITHUB_RUN_ATTEMPT")}, "source_manifest": captured, "build_provenance": build,
                "manifest": ref(manifest), "body_manifest": ref(bodies), "frozen_closure": ref(freeze),
                "runtime_overlay": self.artifact("unit-overlay.json", {"status": "admitted", "replacements": replacements,
                                                  "native_producer_evidence": [self.evidence]}),
                "runtime_guards": {python: ref(Path(python))["sha256"], str(provider): ref(provider)["sha256"]},
                "interpreters": {"W": python, "P": python}, "installed_probes": probes,
                "case_timeout_seconds": 5, "environment": {}, "output": str(self.root / "unit-actual-attempt")}

    def test_executor_runs_exact_whole_unit_corpus_without_creating_acceptance(self) -> None:
        config = self.unit_execution_config()
        receipt = workflow.compatibility_execute(config)
        self.assertEqual(receipt["attempted"], 100)
        self.assertEqual(receipt["assertions_exit_zero"], 100)
        self.assertIsNone(receipt["full_acceptance_percent"])
        self.assertEqual(receipt["qualification_status"], "pending")
        self.assertEqual(receipt["github_identity"]["GITHUB_RUN_ID"], "12345")
        self.assertEqual(receipt["github_identity"]["GITHUB_RUN_ATTEMPT"], "1")
        self.assertEqual(len(receipt["github_identity"]), 12)
        rows = json.loads((Path(config["output"]) / "attempts.json").read_text())
        self.assertEqual(len({r["id"] for r in rows}), 100)
        self.assertTrue(all(r["attempt_number"] == 1 and r["cleanup"]["leaseReleaseSafe"] for r in rows))
        with self.assertRaisesRegex(ValueError, "fresh external"):
            workflow.compatibility_execute(config)

    def test_executor_binds_actual_dynamic_run_ids_without_predicting_dispatch(self) -> None:
        config = self.unit_execution_config()
        self.assertNotIn("GITHUB_RUN_ID", config["github_identity"])
        self.assertNotIn("GITHUB_RUN_ATTEMPT", config["github_identity"])
        with patch.object(workflow, "compatibility_process") as launch:
            for key in ("GITHUB_RUN_ID", "GITHUB_RUN_ATTEMPT"):
                for wrong in ("", "0", "-1", "abc", "1x", "01"):
                    with self.subTest(key=key, wrong=wrong), patch.dict(os.environ, {key: wrong}):
                        with self.assertRaisesRegex(ValueError, "GitHub identity"): workflow.compatibility_execute(config)
                with patch.dict(os.environ):
                    os.environ.pop(key)
                    with self.assertRaisesRegex(ValueError, "GitHub identity"): workflow.compatibility_execute(config)
            for key in ("GITHUB_SHA", "GITHUB_REF", "GITHUB_WORKFLOW_SHA", "GITHUB_WORKFLOW_REF"):
                with patch.dict(os.environ, {key: "wrong"}):
                    with self.assertRaisesRegex(ValueError, "GitHub identity"): workflow.compatibility_execute(config)
            launch.assert_not_called()

    def test_executor_rejects_input_and_build_mutations_before_any_case(self) -> None:
        config = self.unit_execution_config()
        build = json.loads(workflow.compatibility_artifact(config["build_provenance"]))
        wrong = dict(build, installed_probes_sha256="0" * 64)
        with patch.object(workflow, "compatibility_process") as launch:
            config["build_provenance"] = self.artifact("wrong-build.json", wrong)
            with self.assertRaisesRegex(ValueError, "installed products"):
                workflow.compatibility_execute(config)
            config["build_provenance"] = self.artifact("unit-build-provenance.json", build)
            support = Path(config["manifest"]["path"]).parent / "support.py"
            original = support.read_bytes(); support.write_bytes(b"changed")
            with self.assertRaisesRegex(ValueError, "support changed"):
                workflow.compatibility_execute(config)
            support.write_bytes(original)
            script = support.parent / "scripts/W-BASE-01.py"; script.write_bytes(b"changed")
            with self.assertRaisesRegex(ValueError, "evidence changed"):
                workflow.compatibility_execute(config)
            launch.assert_not_called()

    def test_executor_refuses_changed_allocation_and_overlay_identity(self) -> None:
        config = self.unit_execution_config()
        original_ref = dict(config["manifest"])
        original_raw = workflow.compatibility_artifact(original_ref)
        original = json.loads(original_raw)
        with patch.object(workflow, "compatibility_process") as launch:
            for mutation in ("missing", "extra", "duplicate", "renamed"):
                value = json.loads(json.dumps(original))
                if mutation == "missing": value["records"].pop()
                if mutation == "extra": value["records"].append(dict(value["records"][0]))
                if mutation == "duplicate": value["records"][1]["id"] = value["records"][0]["id"]
                if mutation == "renamed": value["records"][0]["id"] = "W-BASE-99"
                Path(original_ref["path"]).write_text(json.dumps(value))
                ref = {"path": original_ref["path"], "sha256": hashlib.sha256(Path(original_ref["path"]).read_bytes()).hexdigest()}
                with patch.object(workflow, "COMPATIBILITY_MANIFEST_SHA", ref["sha256"]):
                    config["manifest"] = ref
                    with self.assertRaises(ValueError): workflow.compatibility_execute(config)
            Path(original_ref["path"]).write_bytes(original_raw)
            config["manifest"] = original_ref
            overlay = json.loads(workflow.compatibility_artifact(config["runtime_overlay"]))
            first = next(iter(overlay["replacements"]))
            for mutation in ("original", "replacement"):
                value = json.loads(json.dumps(overlay))
                if mutation == "original": value["replacements"][first]["original_sha256"] = "f" * 64
                else: value["replacements"][first]["replacement"]["sha256"] = "f" * 64
                config["runtime_overlay"] = self.artifact("unit-mutated-overlay.json", value)
                with self.assertRaises(ValueError): workflow.compatibility_execute(config)
            launch.assert_not_called()

    def test_executor_detects_post_case_source_input_and_install_tampering(self) -> None:
        original_root = self.root
        real_process = workflow.compatibility_process
        for target in ("source", "input", "install", "copied-body"):
            with self.subTest(target=target):
                self.root = original_root / target; self.root.mkdir()
                config = self.unit_execution_config()
                tampered = False
                original_probe = workflow.subprocess.check_output
                def probe_after(*args, **kwargs):
                    value = original_probe(*args, **kwargs)
                    if target == "install" and tampered and "-c" in args[0]:
                        value = json.loads(value); value["version"] = "changed"; return json.dumps(value).encode()
                    return value
                def one_case(*args):
                    nonlocal tampered
                    result = real_process(*args)
                    tampered = True
                    if target == "source":
                        (Path(config["source_root"]) / "crates/unit/src/lib.rs").write_text("changed")
                    elif target == "input":
                        (Path(config["manifest"]["path"]).parent / "support.py").write_text("changed")
                    elif target == "install":
                        pass
                    else:
                        (Path(config["output"]) / "frozen-execution/support.py").write_text("changed")
                    return result
                with patch.object(workflow, "compatibility_process", side_effect=one_case), \
                     patch.object(workflow.subprocess, "check_output", side_effect=probe_after):
                    with self.assertRaises(ValueError): workflow.compatibility_execute(config)
                receipt = json.loads((Path(config["output"]) / "execution-receipt.json").read_text())
                self.assertIsNotNone(receipt["error"])
                self.assertIsNone(receipt["full_acceptance_percent"])
        self.root = original_root

    def test_executor_stops_at_first_unsafe_case_lease(self) -> None:
        config = self.unit_execution_config()
        def unsafe(argv, cwd, env, timeout, log):
            log.write_text("owned synthetic unsafe lease")
            return {"exit_code": 0, "timed_out": False, "cleanup": {"leaseReleaseSafe": False}}
        with patch.object(workflow, "compatibility_process", side_effect=unsafe) as launch:
            with self.assertRaisesRegex(ValueError, "cleanup is unsafe"): workflow.compatibility_execute(config)
            self.assertEqual(launch.call_count, 1)
        receipt = json.loads((Path(config["output"]) / "execution-receipt.json").read_text())
        self.assertEqual(receipt["attempted"], 1)
        self.assertIsNone(receipt["full_acceptance_percent"])

    def test_current_execution_without_native_admission_cannot_emit_score(self) -> None:
        config = self.unit_execution_config()
        ref = self.artifact("unit-execution-config.json", config)
        args = argparse.Namespace(config=ref["path"], config_sha=ref["sha256"], qualification_wait_seconds=0)
        receipt = {"head": config["head"], "tree": config["tree"], "index_sha256": config["index_sha256"],
                   "source_kind": "git", "dirty": False}
        Path(config["output"]).mkdir()
        summary = self.root / "summary.md"
        with patch.object(workflow, "compatibility_execute", return_value=receipt), \
             patch.dict(os.environ, {"GITHUB_STEP_SUMMARY": str(summary)}), \
             contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(workflow.cmd_compatibility_execute(args), 1)
        self.assertFalse(summary.exists())
        self.assertFalse((Path(config["output"]) / "qualified-report.json").exists())

    def test_same_job_summary_uses_only_qualified_fixed_count_projection(self) -> None:
        config = self.unit_execution_config()
        out = Path(config["output"]); out.mkdir()
        attempts = out / "attempts.json"; attempts.write_text("[]")
        ref = self.artifact("unit-config.json", config)
        receipt = {"source_kind": "git", "dirty": False, **{k: config[k] for k in ("head", "tree", "index_sha256")},
                   "github_identity": dict(config["github_identity"], GITHUB_RUN_ID="12345", GITHUB_RUN_ATTEMPT="1")}
        provenance = self.artifact("unit-provenance.json", dict(receipt, source_manifest=config["source_manifest"]))
        packet = {"attempts": {"path": str(attempts), "sha256": hashlib.sha256(attempts.read_bytes()).hexdigest()}, "provenance": provenance}
        packet_path = out / "owner-admitted-report-packet.json"; packet_path.write_text(json.dumps(packet))
        args = argparse.Namespace(config=ref["path"], config_sha=ref["sha256"], qualification_wait_seconds=0)
        summary_path = self.root / "summary.md"
        counts = {"unexpected_failure_ids": [], "correct_file": 95}
        result = {"denominator": 100, "by_area": {"BASE": counts}, "documentation_subset": counts,
                  "total": counts, "full_acceptance_percent": 95, "threshold_met": True,
                  "captured_stdout": "OWNED-RESOURCE-SENTINEL", "saved_document": "OWNED-RESOURCE-SENTINEL"}
        with patch.object(workflow, "compatibility_execute", return_value=receipt), \
             patch.object(workflow, "compatibility_report", return_value=result) as report, \
             patch.dict(os.environ, {"GITHUB_STEP_SUMMARY": str(summary_path)}), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            bad = json.loads(json.dumps(packet)); bad["attempts"]["sha256"] = "f" * 64
            packet_path.write_text(json.dumps(bad))
            self.assertEqual(workflow.cmd_compatibility_execute(args), 1)
            report.assert_not_called()
            packet_path.write_text(json.dumps(packet))
            self.assertEqual(workflow.cmd_compatibility_execute(args), 0)
        summary = summary_path.read_text()
        self.assertNotIn("OWNED-RESOURCE-SENTINEL", summary)
        self.assertIn('"full_acceptance_percent": 95', summary)
        self.assertLess(len(summary.encode()), 16384)

    def test_actual_case_timeout_reaps_its_owned_process_group(self) -> None:
        # Safe real-function Base discriminator. No actual child or signal.
        class Child:
            pid = 900001
            returncode = None
            def __init__(self):
                self.waits = []
            def wait(self, timeout):
                self.waits.append(timeout)
                self.returncode = 0
                return 0
            def poll(self):
                return self.returncode
        child = Child()
        observed = {}
        signals = []
        failure = OSError("owned observer failure")
        mock_log = self.root / "mock-observer.log"
        lease_path = mock_log.with_suffix(".lease.json")
        def launch(*args, **kwargs):
            observed["spawn_term_blocked"] = workflow.signal.SIGTERM in workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set())
            return child
        def observer(*args, **kwargs):
            observed.setdefault("primary", json.loads(lease_path.read_text()) if lease_path.exists() else None)
            raise failure
        def signal_request(group, value):
            if value == 0:
                raise ProcessLookupError
            signals.append(int(value))
        with patch.object(workflow.subprocess, "Popen", side_effect=launch), \
             patch.object(workflow.subprocess, "check_output", side_effect=observer), \
             patch.object(workflow.os, "killpg", side_effect=signal_request):
            with self.assertRaises(OSError) as caught:
                workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, mock_log)
        print("F373 SAFE_BASE " + json.dumps(dict(observed, signals=signals, waits=child.waits)), file=sys.stderr)
        self.assertIs(caught.exception, failure)
        self.assertIsNotNone(observed["primary"], "actual PID receipt must precede the first fallible observer")
        self.assertEqual(observed["primary"]["pid"], child.pid)
        self.assertFalse(observed["spawn_term_blocked"], "supervisor must not add a blocked TERM to the child")
        self.assertEqual(signals, [], "an unobserved or already waited child grants no nonzero signal")
        self.assertTrue(child.waits, "every actual launch must reach a finally-wait attempt")
        original_handler = workflow.signal.getsignal(workflow.signal.SIGTERM)
        original_mask = workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set())
        for finding in ("D1-late-final-term", "D1-preserve-first-error", "D2-observer-timeout"):
            with self.subTest(microscope_finding=finding):
                finding_log = self.root / (finding + ".log")
                finding_lease = finding_log.with_suffix(".lease.json")
                state = {"waits": [], "late_term": False, "nonzero_signals": []}
                first = (subprocess.TimeoutExpired(["/bin/ps", "owned fake child"], 5)
                         if finding == "D2-observer-timeout" else OSError("owned first observer error"))
                class CompletedChild:
                    pid = 900003
                    returncode = None
                    def wait(self, timeout):
                        state["waits"].append(timeout)
                        self.returncode = 0
                        return 0
                    def poll(self):
                        return self.returncode
                completed = CompletedChild()
                def finding_observer(argv, **kwargs):
                    self.assertEqual(json.loads(finding_lease.read_text())["pid"], completed.pid)
                    if "-axo" in argv:
                        return b""
                    if finding != "D1-late-final-term":
                        raise first
                    return f"{completed.pid} {os.getpid()} {os.getuid()} {completed.pid} Mon Nov 16 12:00:00 2026".encode()
                real_fsync = os.fsync
                def final_fsync(fd):
                    real_fsync(fd)
                    if finding.startswith("D1") and completed.returncode is not None and not state["late_term"]:
                        state["late_term"] = True
                        # Invoke only this process's installed Python handler.
                        # No actual signal or real child is used in this probe.
                        handler = workflow.signal.getsignal(workflow.signal.SIGTERM)
                        self.assertTrue(callable(handler))
                        handler(workflow.signal.SIGTERM, None)
                def reject_signal(group, value):
                    state["nonzero_signals"].append(int(value))
                    raise AssertionError("completed fake child cannot authorize a signal")
                observed_error = None
                returned = None
                with patch.object(workflow.subprocess, "Popen", return_value=completed), \
                     patch.object(workflow.subprocess, "check_output", side_effect=finding_observer), \
                     patch.object(workflow.os, "fsync", side_effect=final_fsync), \
                     patch.object(workflow.os, "killpg", side_effect=reject_signal):
                    try:
                        returned = workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 30, finding_log)
                    except BaseException as error:
                        observed_error = error
                lease = json.loads(finding_lease.read_text())
                print("F373 MICROSCOPE_CONTROL " + json.dumps({"finding": finding, "state": state,
                      "error_type": type(observed_error).__name__ if observed_error is not None else None,
                      "same_first_error": observed_error is first, "returned": returned,
                      "cleanup": lease["cleanup"], "timed_out": lease["timed_out"]}), file=sys.stderr)
                self.assertIs(workflow.signal.getsignal(workflow.signal.SIGTERM), original_handler)
                self.assertEqual(workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set()), original_mask)
                self.assertTrue(state["waits"], "actual finally wait is retained on every fault path")
                self.assertEqual(state["nonzero_signals"], [])
                if finding == "D1-late-final-term":
                    self.assertTrue(state["late_term"])
                    self.assertIsInstance(observed_error, InterruptedError, "late captured parent TERM must stop the caller")
                    self.assertIsNone(returned)
                else:
                    self.assertIs(observed_error, first, "observer failure remains the exact original primary object")
                    self.assertIsNone(returned)
                    self.assertFalse(lease["cleanup"]["leaseReleaseSafe"])
                    self.assertFalse(lease["timed_out"], "observer timeout is not the case wait timeout")

        for case in ("normal", "reuse-after-wait", "uid", "ppid", "pgid", "start-changed",
                     "missing-observer", "ignored-term", "wait-error", "persist-error", "interrupt", "timeout-observer-error"):
            with self.subTest(process_control=case):
                case_log = self.root / (case + ".log")
                case_lease = case_log.with_suffix(".lease.json")
                calls = []
                observations = []
                state = {"launched": False, "persist_failed": False, "identity_calls": 0}
                first_error = OSError("owned " + case)
                class ControlledChild:
                    pid = 900002
                    returncode = None
                    def wait(self, timeout):
                        calls.append(("wait", timeout))
                        if case == "wait-error":
                            raise first_error
                        if case in ("start-changed", "ignored-term", "timeout-observer-error") or (case == "normal" and not any(call[0] == "TERM" for call in calls)):
                            raise subprocess.TimeoutExpired("owned fake child", timeout)
                        self.returncode = -15 if any(call[0] == "TERM" for call in calls) else 0
                        return self.returncode
                    def poll(self):
                        return self.returncode
                controlled = ControlledChild()
                def fake_launch(*args, **kwargs):
                    state["launched"] = True
                    self.assertFalse(workflow.signal.SIGTERM in workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set()))
                    self.assertTrue(case_lease.exists(), "exclusive lease exists before Popen")
                    if case == "interrupt":
                        workflow.signal.getsignal(workflow.signal.SIGTERM)(workflow.signal.SIGTERM, None)
                    return controlled
                def fake_observer(argv, **kwargs):
                    primary = json.loads(case_lease.read_text())
                    if case == "persist-error":
                        self.assertNotIn("pid", primary, "the injected primary write really failed")
                    else:
                        self.assertEqual(primary["pid"], controlled.pid)
                        self.assertEqual(primary["requested_pgid"], controlled.pid)
                    self.assertEqual(primary["cwd"], str(self.root))
                    self.assertNotIn("environment", primary)
                    observations.append(argv)
                    if "-axo" in argv:
                        return (str(controlled.pid) if case in ("reuse-after-wait", "start-changed", "ignored-term", "wait-error", "timeout-observer-error") else "").encode()
                    state["identity_calls"] += 1
                    if case == "missing-observer" or (case == "timeout-observer-error" and state["identity_calls"] > 1):
                        raise first_error
                    pid, ppid, uid, pgid = controlled.pid, os.getpid(), os.getuid(), controlled.pid
                    if case == "uid": uid += 1
                    if case == "ppid": ppid += 1
                    if case == "pgid": pgid += 1
                    start = "Mon Nov 16 12:00:00 2026"
                    if case == "start-changed" and state["identity_calls"] > 1:
                        start = "Mon Nov 16 12:00:01 2026"
                    return f"{pid} {ppid} {uid} {pgid} {start}".encode()
                def fake_signal(group, value):
                    self.assertEqual(group, controlled.pid)
                    self.assertEqual(value, workflow.signal.SIGTERM)
                    self.assertIsNone(controlled.returncode)
                    calls.append(("TERM", int(value)))
                real_write = os.write
                def controlled_write(fd, data):
                    if case == "persist-error" and state["launched"] and not state["persist_failed"]:
                        state["persist_failed"] = True
                        raise first_error
                    return real_write(fd, data)
                with patch.object(workflow.subprocess, "Popen", side_effect=fake_launch), \
                     patch.object(workflow.subprocess, "check_output", side_effect=fake_observer), \
                     patch.object(workflow.os, "killpg", side_effect=fake_signal), \
                     patch.object(workflow.os, "write", side_effect=controlled_write):
                    if case in ("uid", "ppid", "pgid"):
                        with self.assertRaisesRegex(ValueError, "not owned"):
                            workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, case_log)
                    elif case in ("missing-observer", "wait-error", "persist-error"):
                        with self.assertRaises(OSError) as caught:
                            workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, case_log)
                        self.assertIs(caught.exception, first_error)
                    elif case == "interrupt":
                        with self.assertRaisesRegex(InterruptedError, "supervisor interrupted"):
                            workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, case_log)
                    else:
                        result = workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, case_log)
                        self.assertEqual(set(result), {"exit_code", "timed_out", "cleanup"})
                        if case == "normal":
                            self.assertTrue(result["timed_out"])
                            self.assertEqual(result["cleanup"]["signals"], ["SIGTERM"])
                            self.assertTrue(result["cleanup"]["leaseReleaseSafe"])
                        else:
                            self.assertFalse(result["cleanup"]["leaseReleaseSafe"])
                        if case == "timeout-observer-error":
                            self.assertTrue(result["timed_out"], "expected timeout stays the first classification")
                lease = json.loads(case_lease.read_text())
                if case == "timeout-observer-error":
                    self.assertEqual(lease["timeout"]["type"], "TimeoutExpired")
                    self.assertTrue(any(error["type"] == "OSError" and error["message"] == str(first_error) for error in lease["cleanup_errors"]))
                    self.assertFalse(lease["actually_waited"])
                self.assertTrue(any(call[0] == "wait" for call in calls))
                if case in ("uid", "ppid", "pgid", "start-changed", "missing-observer", "reuse-after-wait", "persist-error", "interrupt", "timeout-observer-error"):
                    self.assertFalse(any(call[0] == "TERM" for call in calls))
                if case in ("start-changed", "ignored-term", "wait-error"):
                    self.assertFalse(lease["cleanup"]["leaseReleaseSafe"])
                if case == "ignored-term":
                    self.assertEqual(lease["cleanup"]["signals"], ["SIGTERM"])
                    self.assertFalse(lease["actually_waited"])
                    self.assertLessEqual(calls[-1][1], 20)
                self.assertIs(workflow.signal.getsignal(workflow.signal.SIGTERM), original_handler)
                self.assertEqual(workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set()), original_mask)
                print("F373 MOCK_CONTROL " + json.dumps({"case": case, "waits_and_signals": calls, "cleanup": lease["cleanup"]}), file=sys.stderr)

        for collision in ("regular", "symlink", "log", "blocked-term"):
            with self.subTest(prelaunch=collision):
                denied_log = self.root / ("denied-" + collision + ".log")
                denied_lease = denied_log.with_suffix(".lease.json")
                if collision == "regular": denied_lease.write_text("owned existing lease")
                elif collision == "symlink": denied_lease.symlink_to(self.root / "absent-target")
                elif collision == "log": denied_log.write_text("owned existing log")
                else: workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, {workflow.signal.SIGTERM})
                try:
                    with patch.object(workflow.subprocess, "Popen") as not_launched:
                        if collision == "blocked-term":
                            with self.assertRaisesRegex(ValueError, "compatibility supervisor requires SIGTERM unblocked"):
                                workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, denied_log)
                            self.assertIn(workflow.signal.SIGTERM, workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set()))
                        else:
                            with self.assertRaises(FileExistsError):
                                workflow.compatibility_process([sys.executable, "-c", "pass"], self.root, {}, 1, denied_log)
                        not_launched.assert_not_called()
                finally:
                    workflow.signal.pthread_sigmask(workflow.signal.SIG_SETMASK, original_mask)
                self.assertIs(workflow.signal.getsignal(workflow.signal.SIGTERM), original_handler)

        success_log = self.root / "success-mask.log"
        mask_code = "import signal,json;print(json.dumps({'term_blocked':signal.SIGTERM in signal.pthread_sigmask(signal.SIG_BLOCK,set())}),flush=True)"
        success = workflow.compatibility_process([sys.executable, "-c", mask_code], self.root, dict(os.environ), 5, success_log)
        self.assertEqual(success["exit_code"], 0)
        self.assertFalse(success["timed_out"])
        self.assertEqual(success["cleanup"]["signals"], [])
        self.assertTrue(success["cleanup"]["leaseReleaseSafe"])
        self.assertFalse(json.loads(success_log.read_text())["term_blocked"])
        print("F373 ACTUAL_SUCCESS " + json.dumps(dict(success, lease=json.loads(success_log.with_suffix(".lease.json").read_text()), child_output=success_log.read_text())), file=sys.stderr)
        log = self.root / "timeout.log"
        timeout_code = "import signal,time,json\ndef ended(signum,frame):\n print('F373_CHILD_TERM_SENTINEL',flush=True)\n raise SystemExit(23)\nsignal.signal(signal.SIGTERM,ended)\nprint(json.dumps({'term_blocked':signal.SIGTERM in signal.pthread_sigmask(signal.SIG_BLOCK,set())}),flush=True)\ntime.sleep(3)\n"
        result = workflow.compatibility_process([sys.executable, "-c", timeout_code], self.root,
                                               dict(os.environ), 1, log)
        self.assertTrue(result["timed_out"])
        self.assertTrue(result["cleanup"]["groupGone"])
        self.assertTrue(result["cleanup"]["leaderReaped"])
        self.assertTrue(result["cleanup"]["leaseReleaseSafe"])
        self.assertEqual(result["cleanup"]["signals"], ["SIGTERM"])
        self.assertEqual(result["exit_code"], 23)
        self.assertFalse(json.loads(log.read_text().splitlines()[0])["term_blocked"])
        self.assertIn("F373_CHILD_TERM_SENTINEL", log.read_text())
        self.assertIs(workflow.signal.getsignal(workflow.signal.SIGTERM), original_handler)
        self.assertEqual(workflow.signal.pthread_sigmask(workflow.signal.SIG_BLOCK, set()), original_mask)
        print("F373 ACTUAL_TIMEOUT " + json.dumps(dict(result, lease=json.loads(log.with_suffix(".lease.json").read_text()), child_output=log.read_text())), file=sys.stderr)

        # F-X377: extract and exercise the exact marked controller-local
        # read-only process snapshot example from .claude/commands/verify.md.
        import ast
        import signal as std_signal
        import stat as std_stat
        import time as std_time

        workflow_source = workflow.REPO / "scripts/sprint_workflow.py"
        workflow_sha_before = hashlib.sha256(workflow_source.read_bytes()).hexdigest()
        verify_md_path = workflow.REPO / ".claude/commands/verify.md"
        verify_text = verify_md_path.read_text(encoding="utf-8")
        start_marker = "<!-- F-X377:readonly-process-snapshot:start -->"
        end_marker = "<!-- F-X377:readonly-process-snapshot:end -->"
        self.assertEqual(
            verify_text.count(start_marker),
            1,
            "verify.md must contain exactly one F-X377 start marker",
        )
        self.assertEqual(
            verify_text.count(end_marker),
            1,
            "verify.md must contain exactly one F-X377 end marker",
        )
        marked_section = verify_text.split(start_marker, 1)[1].split(end_marker, 1)[0]
        fenced = re.findall(r"```python\n(.*?)\n```", marked_section, flags=re.DOTALL)
        self.assertEqual(
            len(fenced),
            1,
            "F-X377 marked section must contain exactly one python fenced block",
        )
        example_src = fenced[0]
        example_sha = hashlib.sha256(example_src.encode("utf-8")).hexdigest()

        def check_example_ast(source_text: str) -> None:
            tree = ast.parse(source_text)
            func_defs = {
                node.name: node
                for node in tree.body
                if isinstance(node, ast.FunctionDef)
            }
            self.assertIn("readonly_process_snapshot", func_defs)
            self.assertIn("check_workload_primary_absence", func_defs)
            snap_args = [arg.arg for arg in func_defs["readonly_process_snapshot"].args.args]
            self.assertEqual(snap_args, ["output_dir", "label", "live_observers"])
            forbidden_names = {
                "kill",
                "killpg",
                "terminate",
                "compatibility_process",
                "check_output",
                "communicate",
            }
            for node in ast.walk(tree):
                if isinstance(node, ast.Attribute):
                    self.assertNotIn(
                        node.attr,
                        forbidden_names | {"run"},
                        f"read-only observer must not reference .{node.attr}",
                    )
                elif isinstance(node, ast.Name):
                    self.assertNotIn(
                        node.id,
                        forbidden_names,
                        f"read-only observer must not reference {node.id}",
                    )

        def load_example(
            source_text: str = example_src,
            repo_root: Path | None = None,
            pin_sha: str | None = None,
        ) -> dict:
            ns: dict = {}
            exec(compile(source_text, "<verify-f-x377>", "exec"), ns)
            ns["READONLY_REPO_ROOT"] = (
                workflow.REPO.resolve(strict=True) if repo_root is None else repo_root
            )
            ns["READONLY_EXAMPLE_SHA256"] = (
                hashlib.sha256(source_text.encode("utf-8")).hexdigest()
                if pin_sha is None
                else pin_sha
            )
            return ns

        def make_observer_dir(name: str) -> Path:
            target = self.root / ("f377-" + name)
            target.mkdir()
            return target

        def reject_any_signal(*args, **kwargs):
            raise AssertionError(f"read-only observer must never invoke signal APIs: {args}")

        with self.subTest(f377="A377-6-static-ast-and-pins"):
            check_example_ast(example_src)
            ns = load_example()
            self.assertEqual(
                ns["READONLY_PS_ARGV"],
                ("/bin/ps", "-axo", "pid=,ppid=,uid=,ruid=,pgid=,lstart="),
            )
            self.assertEqual(
                ns["READONLY_PS_ENV"],
                {"PATH": "/usr/bin:/bin", "LC_ALL": "C", "LANG": "C", "TZ": "UTC"},
            )

        with self.subTest(f377="C1-A377-1-controlled-euid0-ruid501"):
            ns = load_example()
            out_dir = make_observer_dir("c1")
            live_observers: dict = {}
            c1_rows = (
                "    1     0     0     0     1 Mon Nov 16 12:00:00 2026\n"
                "  317     1   501   501   317 Mon Nov 16 12:00:01 2026\n"
                "910001   317     0   501 910001 Mon Nov 16 12:00:02 2026\n"
            ).encode("ascii")
            launch_obs: dict = {}

            class ControlledC1Child:
                pid = 910001
                returncode = None
                def __init__(self) -> None:
                    self.waits: list[float] = []
                def wait(self, timeout=None):
                    self.waits.append(timeout)
                    self.returncode = 0
                    return 0

            c1_child = ControlledC1Child()

            def fake_popen(argv, *, cwd, env, stdout, stderr, shell, start_new_session):
                launch_obs["argv"] = argv
                launch_obs["cwd"] = cwd
                launch_obs["env"] = env
                launch_obs["shell"] = shell
                launch_obs["start_new_session"] = start_new_session
                launch_obs["term_blocked"] = std_signal.SIGTERM in std_signal.pthread_sigmask(
                    std_signal.SIG_BLOCK, set()
                )
                launch_obs["handler_installed"] = (
                    std_signal.getsignal(std_signal.SIGTERM) is not original_handler
                )
                pre_receipt = json.loads((out_dir / "c1.receipt.json").read_text())
                launch_obs["pre_phase"] = pre_receipt["phase"]
                launch_obs["pre_launch_recorded"] = pre_receipt["launch_recorded"]
                os.write(stdout, c1_rows)
                return c1_child

            with patch.object(sys, "platform", "darwin"), \
                 patch.object(os, "getuid", return_value=501), \
                 patch.object(os, "geteuid", return_value=501), \
                 patch.object(os, "kill", side_effect=reject_any_signal), \
                 patch.object(os, "killpg", side_effect=reject_any_signal), \
                 patch.object(subprocess, "Popen", side_effect=fake_popen):
                res = ns["readonly_process_snapshot"](out_dir, "c1", live_observers)

            self.assertEqual(launch_obs["argv"], list(ns["READONLY_PS_ARGV"]))
            self.assertEqual(launch_obs["env"], ns["READONLY_PS_ENV"])
            self.assertEqual(launch_obs["cwd"], str(workflow.REPO.resolve(strict=True)))
            self.assertFalse(launch_obs["shell"])
            self.assertTrue(launch_obs["start_new_session"])
            self.assertFalse(launch_obs["term_blocked"])
            self.assertTrue(launch_obs["handler_installed"])
            self.assertEqual(launch_obs["pre_phase"], "not-started")
            self.assertFalse(launch_obs["pre_launch_recorded"])
            self.assertEqual(len(c1_child.waits), 1)
            self.assertLessEqual(c1_child.waits[0], 5.0)
            self.assertTrue(res["launch_recorded"])
            self.assertTrue(res["actually_waited"])
            self.assertEqual(res["actual_exit"], 0)
            self.assertTrue(res["output_valid"])
            self.assertTrue(res["observation_success"])
            self.assertTrue(res["observer_reaped"])
            self.assertFalse(res["unresolved"])
            self.assertEqual(res["authority"], "read-only")
            self.assertEqual(res["signals"], [])
            self.assertNotIn("process_identity", res)
            self.assertNotIn("leaseReleaseSafe", res)
            self.assertEqual(res["self_row_state"], "observed")
            self.assertEqual(res["self_row"]["pid"], 910001)
            self.assertEqual(res["self_row"]["uid"], 0)
            self.assertEqual(res["self_row"]["ruid"], 501)
            self.assertEqual(res["request"]["launcher_ruid"], 501)
            self.assertEqual(res["request"]["launcher_euid"], 501)
            self.assertEqual(res["request"]["example_sha256"], example_sha)
            self.assertEqual(len(res["rows"]), 3)
            self.assertEqual(live_observers, {})
            disk_receipt = json.loads((out_dir / "c1.receipt.json").read_text())
            self.assertNotIn("process_identity", disk_receipt)
            self.assertNotIn("leaseReleaseSafe", disk_receipt)
            self.assertTrue(disk_receipt["observation_success"])
            self.assertTrue(disk_receipt["primary_receipt_durable"])
            self.assertFalse((out_dir / "c1.fallback-failure.receipt.json").exists())
            self.assertEqual(std_stat.S_IMODE(os.stat(out_dir / "c1.receipt.json").st_mode), 0o600)
            self.assertEqual(std_stat.S_IMODE(os.stat(out_dir / "c1.stdout.txt").st_mode), 0o600)
            self.assertEqual(std_stat.S_IMODE(os.stat(out_dir / "c1.stderr.txt").st_mode), 0o600)
            self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
            self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)

        for c2_case in (
            "non-darwin",
            "unpinned-example",
            "relative-dir",
            "symlink-dir",
            "bad-label",
            "blocked-term",
            "existing-receipt",
            "symlink-receipt",
            "existing-stdout",
            "existing-stderr",
            "prelaunch-write-fail",
            "popen-raises",
        ):
            with self.subTest(f377="C2-" + c2_case):
                ns = load_example(pin_sha="" if c2_case == "unpinned-example" else None)
                out_dir = make_observer_dir("c2-" + c2_case)
                live_observers = {}
                target_dir = out_dir
                label = "c2"
                if c2_case == "relative-dir":
                    target_dir = Path("relative/path")
                elif c2_case == "symlink-dir":
                    link_dir = self.root / "f377-c2-linkdir"
                    link_dir.symlink_to(out_dir)
                    target_dir = link_dir
                elif c2_case == "bad-label":
                    label = "../escape"
                elif c2_case == "existing-receipt":
                    (out_dir / "c2.receipt.json").write_text("KEEP-EXISTING-RECEIPT")
                elif c2_case == "symlink-receipt":
                    (out_dir / "c2.receipt.json").symlink_to(out_dir / "absent-target")
                elif c2_case == "existing-stdout":
                    (out_dir / "c2.stdout.txt").write_text("KEEP-STDOUT")
                elif c2_case == "existing-stderr":
                    (out_dir / "c2.stderr.txt").write_text("KEEP-STDERR")

                popen_err = OSError("c2 popen spawn failure")
                write_err = OSError("c2 prelaunch write failure")
                real_os_write = os.write
                write_failed = False

                def fail_prelaunch_write(fd, data):
                    nonlocal write_failed
                    if c2_case == "prelaunch-write-fail" and not write_failed:
                        write_failed = True
                        raise write_err
                    return real_os_write(fd, data)

                if c2_case == "blocked-term":
                    std_signal.pthread_sigmask(std_signal.SIG_BLOCK, {std_signal.SIGTERM})
                try:
                    plat = "linux" if c2_case == "non-darwin" else "darwin"
                    with patch.object(sys, "platform", plat), \
                         patch.object(os, "kill", side_effect=reject_any_signal), \
                         patch.object(os, "killpg", side_effect=reject_any_signal), \
                         patch.object(os, "write", side_effect=fail_prelaunch_write), \
                         patch.object(subprocess, "Popen", side_effect=popen_err) as mocked_popen:
                        with self.assertRaises((ValueError, OSError)) as caught:
                            ns["readonly_process_snapshot"](target_dir, label, live_observers)
                        if c2_case == "popen-raises":
                            self.assertIs(caught.exception, popen_err)
                            self.assertEqual(mocked_popen.call_count, 1)
                            disk = json.loads((out_dir / "c2.receipt.json").read_text())
                            self.assertIsNone(disk["pid"])
                            self.assertFalse(disk["launch_recorded"])
                            self.assertFalse(disk["actually_waited"])
                            self.assertFalse(disk["observation_success"])
                        else:
                            mocked_popen.assert_not_called()
                            if c2_case == "existing-receipt":
                                self.assertEqual(
                                    (out_dir / "c2.receipt.json").read_text(),
                                    "KEEP-EXISTING-RECEIPT",
                                )
                            elif c2_case == "prelaunch-write-fail":
                                self.assertIs(caught.exception, write_err)
                                fb = json.loads((out_dir / "c2.fallback-failure.receipt.json").read_text())
                                self.assertFalse(fb["primary_receipt_durable"])
                                self.assertTrue(fb["fallback_receipt_durable"])
                                self.assertIsNone(fb["pid"])
                                self.assertFalse(fb["launch_recorded"])
                            elif c2_case == "blocked-term":
                                self.assertIn(
                                    std_signal.SIGTERM,
                                    std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()),
                                )
                finally:
                    std_signal.pthread_sigmask(std_signal.SIG_SETMASK, original_mask)
                self.assertEqual(live_observers, {})
                self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
                self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)

        for c3_case in ("primary-fail-fallback-ok", "both-primary-and-fallback-fail"):
            with self.subTest(f377="C3-" + c3_case):
                ns = load_example()
                out_dir = make_observer_dir("c3-" + c3_case)
                live_observers = {}
                state = {"launched": False, "primary_failed": False}
                primary_err = OSError("c3 primary launch persist failure")
                fallback_err = OSError("c3 fallback persist failure")

                class C3Child:
                    pid = 910003
                    returncode = None
                    def __init__(self) -> None:
                        self.waits: list[float] = []
                    def wait(self, timeout=None):
                        self.waits.append(timeout)
                        self.returncode = 0
                        return 0

                c3_child = C3Child()
                real_os_write = os.write
                real_os_open = os.open

                def c3_popen(*args, **kwargs):
                    state["launched"] = True
                    return c3_child

                def c3_write(fd, data):
                    if state["launched"] and not state["primary_failed"]:
                        state["primary_failed"] = True
                        raise primary_err
                    return real_os_write(fd, data)

                def c3_open(path, flags, mode=0o777):
                    if (
                        c3_case == "both-primary-and-fallback-fail"
                        and str(path).endswith(".fallback-failure.receipt.json")
                    ):
                        raise fallback_err
                    return real_os_open(path, flags, mode)

                with patch.object(sys, "platform", "darwin"), \
                     patch.object(os, "kill", side_effect=reject_any_signal), \
                     patch.object(os, "killpg", side_effect=reject_any_signal), \
                     patch.object(subprocess, "Popen", side_effect=c3_popen), \
                     patch.object(os, "write", side_effect=c3_write), \
                     patch.object(os, "open", side_effect=c3_open):
                    with self.assertRaises(OSError) as caught:
                        ns["readonly_process_snapshot"](out_dir, "c3", live_observers)

                self.assertIs(caught.exception, primary_err)
                self.assertEqual(c3_child.waits, [20.0])
                self.assertEqual(live_observers, {})
                if c3_case == "primary-fail-fallback-ok":
                    fb = json.loads((out_dir / "c3.fallback-failure.receipt.json").read_text())
                    self.assertEqual(fb["pid"], 910003)
                    self.assertFalse(fb["launch_recorded"])
                    self.assertFalse(fb["primary_receipt_durable"])
                    self.assertTrue(fb["fallback_receipt_durable"])
                    self.assertTrue(fb["actually_waited"])
                    self.assertTrue(fb["observer_reaped"])
                    self.assertFalse(fb["observation_success"])
                    self.assertEqual(fb["primary_error"]["type"], "OSError")
                    self.assertEqual(fb["signals"], [])
                else:
                    self.assertFalse((out_dir / "c3.fallback-failure.receipt.json").exists())
                    attached = getattr(caught.exception, "observer_receipt", None)
                    self.assertIsNotNone(attached)
                    self.assertEqual(attached["pid"], 910003)
                    self.assertFalse(attached["primary_receipt_durable"])
                    self.assertFalse(attached["fallback_receipt_durable"])
                    self.assertTrue(attached["unresolved"])
                    self.assertEqual(attached["disposition"], "durability-failed")
                    self.assertFalse(attached["observation_success"])
                    self.assertTrue(
                        any(
                            e["type"] == "OSError" and "fallback" in e["message"]
                            for e in attached["supplemental_errors"]
                        )
                    )
                self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
                self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)

        for c4_case in ("first-timeout-finally-ok", "both-timeout-unresolved", "wait-raises-finally-ok", "wait-raises-finally-timeout"):
            with self.subTest(f377="C4-" + c4_case):
                ns = load_example()
                out_dir = make_observer_dir("c4-" + c4_case)
                live_observers = {}
                first_to = subprocess.TimeoutExpired(list(ns["READONLY_PS_ARGV"]), 5.0)
                second_to = subprocess.TimeoutExpired(list(ns["READONLY_PS_ARGV"]), 20.0)
                wait_oserr = OSError("c4 initial wait failure")

                class C4Child:
                    pid = 910004
                    returncode = None
                    def __init__(self) -> None:
                        self.waits: list[float] = []
                    def wait(self, timeout=None):
                        self.waits.append(timeout)
                        if len(self.waits) == 1:
                            if c4_case.startswith("wait-raises"):
                                raise wait_oserr
                            raise first_to
                        if c4_case in ("both-timeout-unresolved", "wait-raises-finally-timeout"):
                            raise second_to
                        self.returncode = 0
                        return 0

                c4_child = C4Child()

                def c4_popen(*args, **kwargs):
                    os.write(kwargs["stdout"], b"910004 1 0 501 910004 Mon Nov 16 12:00:00 2026\n")
                    return c4_child

                with patch.object(sys, "platform", "darwin"), \
                     patch.object(os, "kill", side_effect=reject_any_signal), \
                     patch.object(os, "killpg", side_effect=reject_any_signal), \
                     patch.object(subprocess, "Popen", side_effect=c4_popen):
                    with self.assertRaises((subprocess.TimeoutExpired, OSError)) as caught:
                        ns["readonly_process_snapshot"](out_dir, "c4", live_observers)

                disk = json.loads((out_dir / "c4.receipt.json").read_text())
                self.assertEqual(len(c4_child.waits), 2)
                self.assertLessEqual(c4_child.waits[0], 5.0)
                self.assertEqual(c4_child.waits[1], 20.0)
                self.assertEqual(disk["signals"], [])
                self.assertFalse(disk["observation_success"])
                if c4_case == "first-timeout-finally-ok":
                    self.assertIs(caught.exception, first_to)
                    self.assertTrue(disk["timed_out"])
                    self.assertEqual(disk["timeout_boundary"], "initial-wait-5s")
                    self.assertTrue(disk["actually_waited"])
                    self.assertEqual(disk["actual_exit"], 0)
                    self.assertTrue(disk["observer_reaped"])
                    self.assertFalse(disk["unresolved"])
                    self.assertEqual(live_observers, {})
                elif c4_case == "both-timeout-unresolved":
                    self.assertIs(caught.exception, first_to)
                    self.assertTrue(disk["timed_out"])
                    self.assertEqual(disk["timeout_boundary"], "initial-and-finally-wait")
                    self.assertFalse(disk["actually_waited"])
                    self.assertIsNone(disk["actual_exit"])
                    self.assertFalse(disk["observer_reaped"])
                    self.assertTrue(disk["unresolved"])
                    self.assertFalse(disk["output_valid"])
                    self.assertIsNone(disk["row_count"])
                    self.assertIsNone(disk["stdout_bytes"])
                    self.assertIs(live_observers.get(910004), c4_child)
                    self.assertEqual(disk["supplemental_errors"][0]["type"], "TimeoutExpired")
                elif c4_case == "wait-raises-finally-ok":
                    self.assertIs(caught.exception, wait_oserr)
                    self.assertFalse(disk["timed_out"])
                    self.assertTrue(disk["actually_waited"])
                    self.assertTrue(disk["observer_reaped"])
                    self.assertFalse(disk["unresolved"])
                    self.assertEqual(live_observers, {})
                else:
                    self.assertIs(caught.exception, wait_oserr)
                    self.assertTrue(disk["timed_out"])
                    self.assertEqual(disk["timeout_boundary"], "finally-wait-20s")
                    self.assertFalse(disk["actually_waited"])
                    self.assertTrue(disk["unresolved"])
                    self.assertIs(live_observers.get(910004), c4_child)
                self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
                self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)

        for c5_case in (
            "popen-return-stop-persist-ok",
            "popen-return-stop-persist-fail",
            "first-persist-stop-persist-ok",
            "first-persist-stop-persist-fail",
            "early-stop-before-popen",
            "late-stop-final-fsync",
            "late-stop-during-close",
            "restore-handler-fault-keeps-first-error",
        ):
            with self.subTest(f377="C5-A377-7-" + c5_case):
                ns = load_example()
                out_dir = make_observer_dir("c5-" + c5_case)
                live_observers = {}
                state = {
                    "launched": False,
                    "first_persist_seen": False,
                    "late_fired": False,
                    "retained_before_wait": False,
                    "handler_active_at_popen": False,
                    "term_unblocked_at_popen": False,
                }
                persist_err = OSError("c5 first persist failure")
                restore_err = OSError("c5 handler restore failure")

                class C5Child:
                    pid = 910005
                    returncode = None
                    def __init__(self) -> None:
                        self.waits: list[float] = []
                    def wait(self, timeout=None):
                        state["retained_before_wait"] = live_observers.get(self.pid) is self
                        self.waits.append(timeout)
                        self.returncode = 0
                        return 0

                c5_child = C5Child()
                real_os_write = os.write
                real_os_fsync = os.fsync
                real_os_close = os.close
                real_monotonic = std_time.monotonic
                real_signal_fn = std_signal.signal

                def c5_monotonic():
                    if c5_case == "early-stop-before-popen" and not state["late_fired"]:
                        state["late_fired"] = True
                        h = std_signal.getsignal(std_signal.SIGTERM)
                        self.assertIsNot(h, original_handler)
                        h(std_signal.SIGTERM, None)
                    return real_monotonic()

                def c5_popen(*args, **kwargs):
                    h = std_signal.getsignal(std_signal.SIGTERM)
                    state["handler_active_at_popen"] = h is not original_handler
                    state["term_unblocked_at_popen"] = std_signal.SIGTERM not in std_signal.pthread_sigmask(
                        std_signal.SIG_BLOCK, set()
                    )
                    real_os_write(kwargs["stdout"], b"910005 1 0 501 910005 Mon Nov 16 12:00:00 2026\n")
                    state["launched"] = True
                    if c5_case.startswith("popen-return-stop"):
                        h(std_signal.SIGTERM, None)
                    return c5_child

                def c5_write(fd, data):
                    if state["launched"] and not state["first_persist_seen"]:
                        state["first_persist_seen"] = True
                        if c5_case == "first-persist-stop-persist-fail":
                            std_signal.getsignal(std_signal.SIGTERM)(std_signal.SIGTERM, None)
                            raise persist_err
                        if c5_case == "popen-return-stop-persist-fail":
                            raise persist_err
                        if c5_case == "restore-handler-fault-keeps-first-error":
                            raise persist_err
                    return real_os_write(fd, data)

                def c5_fsync(fd):
                    real_os_fsync(fd)
                    if c5_case == "first-persist-stop-persist-ok" and state["launched"] and not state["late_fired"]:
                        state["late_fired"] = True
                        std_signal.getsignal(std_signal.SIGTERM)(std_signal.SIGTERM, None)
                    elif c5_case == "late-stop-final-fsync" and c5_child.returncode is not None and not state["late_fired"]:
                        state["late_fired"] = True
                        std_signal.getsignal(std_signal.SIGTERM)(std_signal.SIGTERM, None)

                def c5_close(fd):
                    real_os_close(fd)
                    if c5_case == "late-stop-during-close" and c5_child.returncode is not None and not state["late_fired"]:
                        # Fire on receipt_fd close (after final primary receipt exists with observation_success=True).
                        disk_now = json.loads((out_dir / "c5.receipt.json").read_text())
                        if disk_now.get("phase") == "finished":
                            state["late_fired"] = True
                            std_signal.getsignal(std_signal.SIGTERM)(std_signal.SIGTERM, None)

                def c5_signal(sig, handler):
                    if c5_case == "restore-handler-fault-keeps-first-error" and handler is original_handler:
                        real_signal_fn(sig, handler)
                        raise restore_err
                    return real_signal_fn(sig, handler)

                with patch.object(sys, "platform", "darwin"), \
                     patch.object(os, "kill", side_effect=reject_any_signal), \
                     patch.object(os, "killpg", side_effect=reject_any_signal), \
                     patch.object(std_time, "monotonic", side_effect=c5_monotonic), \
                     patch.object(subprocess, "Popen", side_effect=c5_popen) as c5_mock_popen, \
                     patch.object(os, "write", side_effect=c5_write), \
                     patch.object(os, "fsync", side_effect=c5_fsync), \
                     patch.object(os, "close", side_effect=c5_close), \
                     patch.object(std_signal, "signal", side_effect=c5_signal):
                    with self.assertRaises((InterruptedError, OSError)) as caught:
                        ns["readonly_process_snapshot"](out_dir, "c5", live_observers)

                self.assertEqual(live_observers, {})
                self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
                self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)

                if c5_case == "early-stop-before-popen":
                    c5_mock_popen.assert_not_called()
                    self.assertIsInstance(caught.exception, InterruptedError)
                    disk = json.loads((out_dir / "c5.receipt.json").read_text())
                    self.assertFalse(disk["launch_recorded"])
                    self.assertFalse(disk["observation_success"])
                elif c5_case in ("popen-return-stop-persist-ok", "first-persist-stop-persist-ok"):
                    self.assertTrue(state["handler_active_at_popen"])
                    self.assertTrue(state["term_unblocked_at_popen"])
                    self.assertTrue(state["retained_before_wait"])
                    self.assertIsInstance(caught.exception, InterruptedError)
                    self.assertEqual(c5_child.waits, [20.0])
                    disk = json.loads((out_dir / "c5.receipt.json").read_text())
                    self.assertTrue(disk["launch_recorded"])
                    self.assertTrue(disk["actually_waited"])
                    self.assertTrue(disk["observer_reaped"])
                    self.assertFalse(disk["observation_success"])
                    self.assertEqual(disk["signals"], [])
                elif c5_case in ("popen-return-stop-persist-fail", "first-persist-stop-persist-fail"):
                    self.assertTrue(state["handler_active_at_popen"])
                    self.assertTrue(state["term_unblocked_at_popen"])
                    self.assertTrue(state["retained_before_wait"])
                    self.assertIs(caught.exception, persist_err)
                    self.assertEqual(c5_child.waits, [20.0])
                    fb = json.loads((out_dir / "c5.fallback-failure.receipt.json").read_text())
                    self.assertEqual(fb["pid"], 910005)
                    self.assertEqual(fb["primary_error"]["type"], "OSError")
                    self.assertTrue(
                        any(e["type"] == "InterruptedError" for e in fb["supplemental_errors"])
                    )
                    self.assertTrue(fb["actually_waited"])
                    self.assertFalse(fb["observation_success"])
                    self.assertEqual(fb["signals"], [])
                elif c5_case == "late-stop-final-fsync":
                    self.assertIsInstance(caught.exception, InterruptedError)
                    disk = json.loads((out_dir / "c5.receipt.json").read_text())
                    self.assertFalse(disk["observation_success"])
                    self.assertEqual(disk["disposition"], "interrupted")
                    self.assertEqual(disk["primary_error"]["type"], "InterruptedError")
                elif c5_case == "late-stop-during-close":
                    self.assertIsInstance(caught.exception, InterruptedError)
                    fb = json.loads((out_dir / "c5.fallback-failure.receipt.json").read_text())
                    self.assertFalse(fb["observation_success"])
                    self.assertEqual(fb["disposition"], "interrupted")
                    self.assertEqual(fb["primary_error"]["type"], "InterruptedError")
                elif c5_case == "restore-handler-fault-keeps-first-error":
                    self.assertIs(caught.exception, persist_err)
                    attached = getattr(caught.exception, "observer_receipt", None)
                    self.assertIsNotNone(attached)
                    self.assertTrue(
                        any(e["type"] == "OSError" and "restore" in e["message"] for e in attached["supplemental_errors"])
                    )

        for c6_case in (
            "nonzero-exit",
            "malformed-number",
            "zero-pid",
            "malformed-date",
            "wrong-weekday",
            "duplicate-pid",
            "oversize-stdout",
            "oversize-stderr",
            "unexpected-stderr",
            "over-row-cap",
            "empty-stdout",
        ):
            with self.subTest(f377="C6-" + c6_case):
                ns = load_example()
                out_dir = make_observer_dir("c6-" + c6_case)
                live_observers = {}
                exit_code = 1 if c6_case == "nonzero-exit" else 0
                stdout_payload = b"100 1 0 501 100 Mon Nov 16 12:00:00 2026\n"
                stderr_payload = b""
                if c6_case == "malformed-number":
                    stdout_payload = b"abc 1 0 501 100 Mon Nov 16 12:00:00 2026\n"
                elif c6_case == "zero-pid":
                    stdout_payload = b"0 1 0 501 100 Mon Nov 16 12:00:00 2026\n"
                elif c6_case == "malformed-date":
                    stdout_payload = b"100 1 0 501 100 Mon Feb 30 12:00:00 2026\n"
                elif c6_case == "wrong-weekday":
                    stdout_payload = b"100 1 0 501 100 Tue Nov 16 12:00:00 2026\n"
                elif c6_case == "duplicate-pid":
                    stdout_payload = (
                        b"100 1 0 501 100 Mon Nov 16 12:00:00 2026\n"
                        b"100 1 501 501 100 Mon Nov 16 12:00:01 2026\n"
                    )
                elif c6_case == "oversize-stdout":
                    stdout_payload = b"x" * (ns["READONLY_MAX_STDOUT_BYTES"] + 1)
                elif c6_case == "oversize-stderr":
                    stderr_payload = b"e" * (ns["READONLY_MAX_STDERR_BYTES"] + 1)
                elif c6_case == "unexpected-stderr":
                    stderr_payload = b"ps: unexpected warning\n"
                elif c6_case == "over-row-cap":
                    ns["READONLY_MAX_ROWS"] = 3
                    stdout_payload = "".join(
                        f"{100 + idx} 1 501 501 {100 + idx} Mon Nov 16 12:00:0{idx} 2026\n"
                        for idx in range(4)
                    ).encode("ascii")
                elif c6_case == "empty-stdout":
                    stdout_payload = b"   \n"

                class C6Child:
                    pid = 910006
                    returncode = None
                    def wait(self, timeout=None):
                        self.returncode = exit_code
                        return exit_code

                def c6_popen(*args, **kwargs):
                    if stdout_payload:
                        os.write(kwargs["stdout"], stdout_payload)
                    if stderr_payload:
                        os.write(kwargs["stderr"], stderr_payload)
                    return C6Child()

                with patch.object(sys, "platform", "darwin"), \
                     patch.object(os, "kill", side_effect=reject_any_signal), \
                     patch.object(os, "killpg", side_effect=reject_any_signal), \
                     patch.object(subprocess, "Popen", side_effect=c6_popen):
                    with self.assertRaises(ValueError):
                        ns["readonly_process_snapshot"](out_dir, "c6", live_observers)

                disk = json.loads((out_dir / "c6.receipt.json").read_text())
                self.assertFalse(disk["observation_success"])
                self.assertFalse(disk["output_valid"])
                self.assertTrue(disk["actually_waited"])
                self.assertEqual(disk["actual_exit"], exit_code)
                self.assertTrue(disk["observer_reaped"])
                self.assertFalse(disk["unresolved"])
                self.assertEqual(disk["signals"], [])
                self.assertEqual((out_dir / "c6.stdout.txt").read_bytes(), stdout_payload)
                self.assertEqual((out_dir / "c6.stderr.txt").read_bytes(), stderr_payload)
                self.assertEqual(disk["stdout_bytes"], len(stdout_payload))
                self.assertEqual(disk["stderr_bytes"], len(stderr_payload))
                self.assertEqual(live_observers, {})

        with self.subTest(f377="C7-A377-5-absence-and-missing-self-row"):
            ns = load_example()
            out_dir = make_observer_dir("c7")
            live_observers = {}
            c7_rows = (
                "    1     0     0     0     1 Mon Nov 16 12:00:00 2026\n"
                "50001     1   501   501 99999 Mon Nov 16 12:00:01 2026\n"
                "50099     1   501   501 60001 Mon Nov 16 12:00:02 2026\n"
            ).encode("ascii")

            class C7Child:
                pid = 910007
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    return 0

            def c7_popen(*args, **kwargs):
                os.write(kwargs["stdout"], c7_rows)
                return C7Child()

            with patch.object(sys, "platform", "darwin"), \
                 patch.object(os, "kill", side_effect=reject_any_signal), \
                 patch.object(os, "killpg", side_effect=reject_any_signal), \
                 patch.object(subprocess, "Popen", side_effect=c7_popen):
                snap = ns["readonly_process_snapshot"](out_dir, "c7", live_observers)

            self.assertTrue(snap["observation_success"])
            self.assertIsNone(snap["self_row"])
            self.assertEqual(snap["self_row_state"], "self_row_unavailable")

            check_abs = ns["check_workload_primary_absence"]
            # Zero primaries
            r_zero = check_abs(snap, [])
            self.assertTrue(r_zero["primary_absence_observed"])
            self.assertEqual(r_zero["checked_primary_count"], 0)
            self.assertEqual(r_zero["self_row_state"], "self_row_unavailable")
            self.assertIsNone(r_zero["self_row"])
            self.assertFalse(r_zero["proves_target_idle"])
            self.assertFalse(r_zero["proves_lock_absence"])
            self.assertFalse(r_zero["proves_descendant_termination"])
            self.assertFalse(r_zero["proves_lifecycle_identity"])
            self.assertFalse(r_zero["proves_previous_waits"])
            self.assertFalse(r_zero["proves_source_or_output_validity"])
            self.assertNotIn("process_identity", r_zero)
            self.assertNotIn("leaseReleaseSafe", r_zero)
            # One absent primary
            r_one = check_abs(snap, [{"pid": 70001, "pgid": 70001}])
            self.assertTrue(r_one["primary_absence_observed"])
            self.assertEqual(r_one["checked_primary_count"], 1)
            # Many absent primaries
            r_many = check_abs(snap, [{"pid": 70001, "pgid": 70001}, {"pid": 70002, "pgid": 70002}])
            self.assertTrue(r_many["primary_absence_observed"])
            self.assertEqual(r_many["checked_primary_count"], 2)
            # PID reuse (pid 50001 present with different pgid 99999)
            r_pid_reuse = check_abs(snap, [{"pid": 50001, "pgid": 50001}])
            self.assertFalse(r_pid_reuse["primary_absence_observed"])
            self.assertEqual(r_pid_reuse["matched_pids"], [50001])
            # Group member with another leader (pid 50099 in pgid 60001)
            r_pgid_member = check_abs(snap, [{"pid": 60001, "pgid": 60001}])
            self.assertFalse(r_pgid_member["primary_absence_observed"])
            self.assertEqual(r_pgid_member["matched_pgids"], [60001])
            # Observer PID refused in workload primary roster
            with self.assertRaises(ValueError):
                check_abs(snap, [{"pid": 910007, "pgid": 910007}])
            # Invalid / failed snapshot refused
            bad_snap = dict(snap, observation_success=False)
            with self.assertRaises(ValueError):
                check_abs(bad_snap, [{"pid": 70001, "pgid": 70001}])
            # Workload lease keys and malformed rows/primaries refused
            with self.assertRaises(ValueError):
                check_abs(dict(snap, leaseReleaseSafe=True), [{"pid": 70001, "pgid": 70001}])
            with self.assertRaises(ValueError):
                check_abs(dict(snap, rows=[{"pid": True, "pgid": 1}]), [{"pid": 70001, "pgid": 70001}])
            with self.assertRaises(ValueError):
                check_abs(snap, [{"pid": True, "pgid": 1}])

        with self.subTest(f377="C3-D1-final-persist-failure-fallback-phase"):
            ns = load_example()
            out_dir = make_observer_dir("c3-final-persist-fail")
            live_observers = {}
            final_persist_err = OSError("final primary persist failure")
            real_os_write = os.write
            state = {"waited": False, "failed_final": False}

            class D1Child:
                pid = 910012
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    state["waited"] = True
                    return 0

            def d1_popen(*args, **kwargs):
                real_os_write(kwargs["stdout"], b"910012 1 0 501 910012 Mon Nov 16 12:00:00 2026\n")
                return D1Child()

            def d1_write(fd, data):
                if state["waited"] and not state["failed_final"]:
                    state["failed_final"] = True
                    raise final_persist_err
                return real_os_write(fd, data)

            with patch.object(sys, "platform", "darwin"), \
                 patch.object(os, "kill", side_effect=reject_any_signal), \
                 patch.object(os, "killpg", side_effect=reject_any_signal), \
                 patch.object(subprocess, "Popen", side_effect=d1_popen), \
                 patch.object(os, "write", side_effect=d1_write):
                with self.assertRaises(OSError) as caught:
                    ns["readonly_process_snapshot"](out_dir, "d1", live_observers)

            self.assertIs(caught.exception, final_persist_err)
            fb = json.loads((out_dir / "d1.fallback-failure.receipt.json").read_text())
            self.assertFalse(fb["observation_success"])
            self.assertFalse(fb["primary_receipt_durable"])
            self.assertTrue(fb["fallback_receipt_durable"])
            self.assertEqual(fb["phase"], "failed")
            self.assertEqual(fb["disposition"], "failed")
            self.assertEqual(fb["primary_error"]["type"], "OSError")
            self.assertEqual(live_observers, {})

        with self.subTest(f377="C5-D2-stdout-close-failure-skips-hash"):
            ns = load_example()
            out_dir = make_observer_dir("c5-stdout-close-fail")
            live_observers = {}
            close_err = OSError("stdout close failure")
            real_os_write = os.write
            real_os_close = os.close
            state = {"stdout_fd": None, "failed": False}

            class D2Child:
                pid = 910013
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    return 0

            def d2_popen(*args, **kwargs):
                state["stdout_fd"] = kwargs["stdout"]
                real_os_write(kwargs["stdout"], b"910013 1 0 501 910013 Mon Nov 16 12:00:00 2026\n")
                return D2Child()

            def d2_close(fd):
                if state["stdout_fd"] is not None and fd == state["stdout_fd"] and not state["failed"]:
                    state["failed"] = True
                    real_os_close(fd)
                    raise close_err
                return real_os_close(fd)

            with patch.object(sys, "platform", "darwin"), \
                 patch.object(os, "kill", side_effect=reject_any_signal), \
                 patch.object(os, "killpg", side_effect=reject_any_signal), \
                 patch.object(subprocess, "Popen", side_effect=d2_popen), \
                 patch.object(os, "close", side_effect=d2_close):
                with self.assertRaises(OSError) as caught:
                    ns["readonly_process_snapshot"](out_dir, "d2", live_observers)

            self.assertIs(caught.exception, close_err)
            disk = json.loads((out_dir / "d2.receipt.json").read_text())
            self.assertFalse(disk["observation_success"])
            self.assertIsNone(disk["stdout_bytes"])
            self.assertIsNone(disk["stdout_sha256"])
            self.assertEqual(disk["stderr_bytes"], 0)
            self.assertEqual(live_observers, {})

        with self.subTest(f377="C8-fault-sensitivity-mutations"):
            # Confirm wrong-behavior mutations are caught by our checks.
            # 1. Accidental signal API introduced in example is rejected by AST check.
            mut_signal = example_src + "\ndef _bad_sig(c):\n    c.terminate()\n"
            with self.assertRaises(AssertionError):
                check_example_ast(mut_signal)
            # 2. Dropped finally wait leaves child unwaited on initial timeout.
            self.assertIn("child.wait(timeout=READONLY_FINALLY_WAIT_SECONDS)", example_src)
            mut_drop_wait = example_src.replace(
                "child.wait(timeout=READONLY_FINALLY_WAIT_SECONDS)",
                "None",
            )
            ns_mut = load_example(mut_drop_wait)
            mut_dir = make_observer_dir("c8-drop-wait")
            mut_waits: list[float] = []
            class MutChild:
                pid = 910008
                returncode = None
                def wait(self, timeout=None):
                    mut_waits.append(timeout)
                    raise subprocess.TimeoutExpired(list(ns_mut["READONLY_PS_ARGV"]), timeout)
            with patch.object(sys, "platform", "darwin"), \
                 patch.object(subprocess, "Popen", return_value=MutChild()):
                with self.assertRaises(subprocess.TimeoutExpired):
                    ns_mut["readonly_process_snapshot"](mut_dir, "m1", {})
            self.assertEqual(len(mut_waits), 1, "mutated example really dropped finally wait")
            # 3. UID coercion mutation rejects setuid EUID=0 / RUID=501 self-row.
            self.assertIn('            receipt["self_row"] = matched_self', example_src)
            mut_uid = example_src.replace(
                '            receipt["self_row"] = matched_self',
                '            if matched_self["uid"] != launcher_ruid:\n                raise ValueError("coerced uid")\n            receipt["self_row"] = matched_self',
            )
            ns_uid = load_example(mut_uid)
            mut_uid_dir = make_observer_dir("c8-uid")
            class MutUidChild:
                pid = 910009
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    return 0
            def mut_uid_popen(*args, **kwargs):
                os.write(kwargs["stdout"], b"910009 1 0 501 910009 Mon Nov 16 12:00:00 2026\n")
                return MutUidChild()
            with patch.object(sys, "platform", "darwin"), \
                 patch.object(os, "getuid", return_value=501), \
                 patch.object(os, "geteuid", return_value=501), \
                 patch.object(subprocess, "Popen", side_effect=mut_uid_popen):
                with self.assertRaisesRegex(ValueError, "coerced uid"):
                    ns_uid["readonly_process_snapshot"](mut_uid_dir, "m2", {})
            # 4. Swallowed first error mutation overwrites primary persist failure with stop.
            self.assertIn("if first_error is None:", example_src)
            mut_first = example_src.replace("if first_error is None:", "if True:")
            ns_first = load_example(mut_first)
            mut_first_dir = make_observer_dir("c8-swallow-first")
            first_state = {"launched": False, "failed": False}
            first_persist_err = OSError("first persist error")
            real_w = os.write
            class MutFirstChild:
                pid = 910011
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    return 0
            def mut_first_popen(*args, **kwargs):
                first_state["launched"] = True
                std_signal.getsignal(std_signal.SIGTERM)(std_signal.SIGTERM, None)
                return MutFirstChild()
            def mut_first_write(fd, data):
                if first_state["launched"] and not first_state["failed"]:
                    first_state["failed"] = True
                    raise first_persist_err
                return real_w(fd, data)
            with patch.object(sys, "platform", "darwin"), \
                 patch.object(subprocess, "Popen", side_effect=mut_first_popen), \
                 patch.object(os, "write", side_effect=mut_first_write):
                with self.assertRaises(InterruptedError):
                    ns_first["readonly_process_snapshot"](mut_first_dir, "m3", {})
            # 5. Handler-installed-after-Popen mutation leaves old handler active during Popen.
            self.assertIn("signal.signal(signal.SIGTERM, handle_term)", example_src)
            mut_late_handler = example_src.replace(
                "        signal.signal(signal.SIGTERM, handle_term)\n        handler_installed = True",
                "        handler_installed = False",
            )
            ns_late_h = load_example(mut_late_handler)
            mut_late_dir = make_observer_dir("c8-late-handler")
            seen_handler_active = []
            class MutLateHChild:
                pid = 910014
                returncode = None
                def wait(self, timeout=None):
                    self.returncode = 0
                    return 0
            def mut_late_popen(*args, **kwargs):
                seen_handler_active.append(
                    std_signal.getsignal(std_signal.SIGTERM) is not original_handler
                )
                os.write(kwargs["stdout"], b"910014 1 0 501 910014 Mon Nov 16 12:00:00 2026\n")
                return MutLateHChild()
            with patch.object(sys, "platform", "darwin"), \
                 patch.object(subprocess, "Popen", side_effect=mut_late_popen):
                ns_late_h["readonly_process_snapshot"](mut_late_dir, "m4", {})
            self.assertEqual(seen_handler_active, [False], "late-handler mutation really lacked prelaunch handler")
            # 6. PID-only absence mutation fails to detect live PGID member.
            self.assertIn("row_pgid in target_pgids", example_src)
            self.assertIn("row_pgid in target_pids", example_src)
            mut_pgid = example_src.replace(
                "row_pgid in target_pgids", "False"
            ).replace("row_pgid in target_pids", "False")
            ns_pgid = load_example(mut_pgid)
            fake_valid_snap = {
                "authority": "read-only",
                "signals": [],
                "pid": 910010,
                "observation_success": True,
                "output_valid": True,
                "actually_waited": True,
                "actual_exit": 0,
                "observer_reaped": True,
                "unresolved": False,
                "primary_receipt_durable": True,
                "self_row_state": "self_row_unavailable",
                "self_row": None,
                "rows": [{"pid": 50099, "ppid": 1, "uid": 501, "ruid": 501, "pgid": 60001, "lstart": "Mon Nov 16 12:00:00 2026", "raw_line": "50099 1 501 501 60001 Mon Nov 16 12:00:00 2026"}],
            }
            self.assertTrue(
                ns_pgid["check_workload_primary_absence"](
                    fake_valid_snap, [{"pid": 60001, "pgid": 60001}]
                )["primary_absence_observed"],
                "PID-only mutation falsely reports absence when PGID member is still present",
            )
            self.assertFalse(
                ns["check_workload_primary_absence"](
                    fake_valid_snap, [{"pid": 60001, "pgid": 60001}]
                )["primary_absence_observed"],
                "real absence helper conservatively rejects present PGID member",
            )

        with self.subTest(f377="A377-3-actual-darwin-snapshot"):
            if sys.platform == "darwin":
                ns = load_example()
                actual_dir = make_observer_dir("actual-darwin")
                live_observers = {}
                with patch.object(os, "kill", side_effect=reject_any_signal), \
                     patch.object(os, "killpg", side_effect=reject_any_signal):
                    actual = ns["readonly_process_snapshot"](actual_dir, "actual-darwin", live_observers)
                self.assertTrue(actual["launch_recorded"])
                self.assertTrue(actual["actually_waited"])
                self.assertEqual(actual["actual_exit"], 0)
                self.assertTrue(actual["output_valid"])
                self.assertTrue(actual["observation_success"])
                self.assertTrue(actual["observer_reaped"])
                self.assertFalse(actual["unresolved"])
                self.assertEqual(actual["authority"], "read-only")
                self.assertEqual(actual["signals"], [])
                self.assertNotIn("process_identity", actual)
                self.assertNotIn("leaseReleaseSafe", actual)
                self.assertEqual(live_observers, {})
                self.assertEqual(actual["self_row_state"], "observed")
                self.assertIsNotNone(actual["self_row"])
                self.assertEqual(actual["self_row"]["pid"], actual["pid"])
                self.assertEqual(actual["self_row"]["ruid"], os.getuid())
                self.assertEqual(actual["request"]["executable_uid"], 0)
                if actual["request"]["launcher_ruid"] != 0:
                    self.assertEqual(actual["self_row"]["uid"], 0)
                    self.assertNotEqual(actual["self_row"]["uid"], actual["self_row"]["ruid"])
                self.assertEqual(std_stat.S_IMODE(os.stat(actual_dir / "actual-darwin.receipt.json").st_mode), 0o600)
                self.assertEqual(std_stat.S_IMODE(os.stat(actual_dir / "actual-darwin.stdout.txt").st_mode), 0o600)
                self.assertEqual(std_stat.S_IMODE(os.stat(actual_dir / "actual-darwin.stderr.txt").st_mode), 0o600)
                self.assertIs(std_signal.getsignal(std_signal.SIGTERM), original_handler)
                self.assertEqual(std_signal.pthread_sigmask(std_signal.SIG_BLOCK, set()), original_mask)
                print(
                    "F377 ACTUAL_DARWIN "
                    + json.dumps(
                        {
                            "pid": actual["pid"],
                            "actual_exit": actual["actual_exit"],
                            "row_count": actual["row_count"],
                            "self_row_state": actual["self_row_state"],
                            "self_uid": actual["self_row"]["uid"],
                            "self_ruid": actual["self_row"]["ruid"],
                            "launcher_ruid": actual["request"]["launcher_ruid"],
                            "launcher_euid": actual["request"]["launcher_euid"],
                            "signals": actual["signals"],
                            "authority": actual["authority"],
                        }
                    ),
                    file=sys.stderr,
                )

        workflow_sha_after = hashlib.sha256(workflow_source.read_bytes()).hexdigest()
        self.assertEqual(workflow_sha_before, workflow_sha_after, "sprint_workflow.py must remain unchanged")

    def qualify(self) -> None:
        observations = [{"observation": "Unit fixture only, never native acceptance", "kind": "source-model",
                         "expected": "unit", "actual": "unit", "evidence": [self.evidence]}]
        facts = {"source_manifest_sha256": self.source["sha256"],
                 "attempts_sha256": self.packet["attempts"]["sha256"],
                 "cases": [dict(id=row["id"], status="unqualified" if row["id"] in workflow.COMPATIBILITY_DIVERGENCES else "qualified",
                                evidence=[self.evidence], source_model=observations, save_reopen=[dict(observations[0], kind="save-reopen")])
                           for row in self.records],
                 "hard_gates": {row["id"]: {"status": "qualified", "evidence": [self.evidence], "observations": observations}
                                for row in self.records if row["area"] in ("XML", "LIFE") or row["id"] == "P-AREA-10"}}
        facts["native_obligations"] = {}
        for row in self.records:
            texts = row.get("additional_native_obligations", [])
            if isinstance(texts, str):
                texts = [texts]
            if texts:
                clauses = [clause.strip() for text in texts for clause in text.split(";") if clause.strip()]
                facts["native_obligations"][row["id"]] = [
                    {"obligation": text, "obligation_sha256": hashlib.sha256(text.encode()).hexdigest(),
                     "status": "qualified", "observations": [dict(observations[0], kind="native")]}
                    for text in clauses]
        self.facts = facts
        self.rebind_qualification()

    def rebind_qualification(self) -> None:
        qualification = self.artifact("facts.json", self.facts)
        self.packet["qualification"] = qualification
        self.packet["qualification_admission"] = self.artifact("admission.json", {
            "qualification_sha256": qualification["sha256"], "source_manifest_sha256": self.source["sha256"],
            "attempts_sha256": self.packet["attempts"]["sha256"], "status": "admitted"})

    def test_assertion_exits_do_not_manufacture_correct_file_credit(self) -> None:
        result = workflow.compatibility_report(self.packet)
        self.assertIsNone(result["full_acceptance_percent"])
        self.assertFalse(result["threshold_met"])
        self.assertEqual(result["total"]["correct_file"], 0)
        self.assertEqual(result["total"]["assertions_exit_zero"], 100)
        self.assertEqual(result["documentation_subset"]["attempted"], 24)
        self.assertEqual(result["total"]["deliberate_divergence"], 2)
        self.assertEqual({area: row["attempted"] for area, row in result["by_area"].items()}, workflow.COMPATIBILITY_COUNTS)

    def test_duplicate_attempt_and_changed_script_are_refused(self) -> None:
        for change in ("duplicate", "script"):
            with self.subTest(change=change):
                rows = [dict(row) for row in self.attempts]
                if change == "duplicate":
                    rows[-1] = rows[0]
                else:
                    rows[0]["script_sha256"] = "f" * 64
                self.packet["attempts"] = self.artifact("attempts.json", rows)
                with self.assertRaises(ValueError):
                    workflow.compatibility_report(self.packet)

    def test_retry_and_unqualified_ci_check_are_refused(self) -> None:
        self.packet["attempts"] = self.artifact("attempts.json", [dict(row, attempt_number=2) for row in self.attempts])
        with self.assertRaisesRegex(ValueError, "immutable first attempt"):
            workflow.compatibility_report(self.packet)
        self.packet["attempts"] = self.artifact("attempts.json", self.attempts)
        packet = self.artifact("packet.json", self.packet)
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(workflow.cmd_compatibility_report(argparse.Namespace(packet=packet["path"], check=True)), 1)
            self.assertEqual(workflow.cmd_compatibility_report(argparse.Namespace(packet=packet["path"], check=False)), 0)

    def test_changed_evidence_and_missing_provider_are_refused(self) -> None:
        Path(self.evidence["path"]).write_text("changed")
        with self.assertRaisesRegex(ValueError, "evidence changed"):
            workflow.compatibility_report(self.packet)
        self.evidence = self.artifact("evidence.json", {"unit_test_only": True})
        del self.packet["dependencies"]["F-X211a"]
        with self.assertRaisesRegex(ValueError, "dependency identities"):
            workflow.compatibility_report(self.packet)

    def test_qualified_facts_require_bound_admission_and_all_owner_safety_gates(self) -> None:
        self.qualify()
        result = workflow.compatibility_report(self.packet)
        self.assertEqual(result["full_acceptance_percent"], 98)
        del self.facts["hard_gates"]["W-LIFE-07"]
        self.rebind_qualification()
        with self.assertRaisesRegex(ValueError, "hard gates"):
            workflow.compatibility_report(self.packet)

    def test_pending_native_fact_keeps_full_metric_unset(self) -> None:
        self.qualify()
        self.facts["hard_gates"]["P-AREA-10"]["status"] = "pending"
        self.rebind_qualification()
        result = workflow.compatibility_report(self.packet)
        self.assertIsNone(result["full_acceptance_percent"])
        self.assertFalse(result["threshold_met"])

    def test_nested_boolean_observations_are_not_qualification(self) -> None:
        for field in ("source_model", "save_reopen", "hard_gate"):
            with self.subTest(field=field):
                self.qualify()
                if field == "hard_gate":
                    self.facts["hard_gates"]["W-LIFE-07"]["observations"] = [{"observation": True}]
                else:
                    self.facts["cases"][0][field] = [{"observation": True}]
                self.rebind_qualification()
                with self.assertRaises(ValueError):
                    workflow.compatibility_report(self.packet)

    def test_each_declared_native_obligation_needs_its_own_bound_proof(self) -> None:
        for selected in ("W-LIFE-07", "P-AREA-10"):
            with self.subTest(selected=selected):
                for row in self.records:
                    if row["id"] == selected:
                        row["additional_native_obligations"] = (
                            ["Native common-serial overflow preflight requires source-level fault injection, unavailable through public constructor",
                             "Weak Arc-state reclamation requires existing native test instrumentation, not invented Python access"]
                            if selected == "W-LIFE-07" else
                            ["Media removal/poster pruning/shared reference refusal native riders; frozen MP4 fixture must have independently authenticated actual playable sample before render acceptance"])
                manifest = self.artifact("manifest.json", {"records": self.records})
                self.packet["manifest"] = manifest
                self.enterContext(patch.object(workflow, "COMPATIBILITY_MANIFEST_SHA", manifest["sha256"]))
                self.qualify()
                # Retain the first real obligation and omit just the second.
                # The generic case-level native gate is still qualified.
                self.assertEqual(len(self.facts["native_obligations"][selected]), 2)
                self.facts["native_obligations"][selected].pop(1)
                self.rebind_qualification()
                with self.assertRaisesRegex(ValueError, "obligation proofs are missing"):
                    workflow.compatibility_report(self.packet)

    def test_boolean_prose_or_failed_script_is_not_correct_file_evidence(self) -> None:
        self.qualify()
        self.facts["cases"][0]["source_model"] = True
        self.rebind_qualification()
        with self.assertRaisesRegex(ValueError, "concrete typed observations"):
            workflow.compatibility_report(self.packet)
        self.qualify()
        self.attempts[0]["exit_code"] = 1
        self.packet["attempts"] = self.artifact("attempts.json", self.attempts)
        self.facts["attempts_sha256"] = self.packet["attempts"]["sha256"]
        self.rebind_qualification()
        with self.assertRaisesRegex(ValueError, "failed or divergent"):
            workflow.compatibility_report(self.packet)

    def declare_named_non_successes(self) -> None:
        assertions = {
            "W-AREA-19": (18, "assert any('Gelasio' in x for x in names)"),
            "P-AREA-02": (40, "assert len(updates)==1"),
            "P-AREA-14": (17, "assert nv.get('descr')=='Description' and nv.get('title')=='Title'"),
        }
        observations = [{"observation": "Unit fixture only, never native acceptance", "kind": "source-model",
                         "expected": "unit", "actual": "unit", "evidence": [self.evidence]}]
        cases = []
        for case_id, (line, assertion) in assertions.items():
            path = self.root / f"{case_id}-stderr.log"
            path.write_text(f'Traceback (most recent call last):\n  File "/frozen/scripts/{case_id}.py", line {line}, in <module>\n    {assertion}\nAssertionError\n')
            evidence = {"path": str(path), "sha256": hashlib.sha256(path.read_bytes()).hexdigest()}
            attempt = next(row for row in self.attempts if row["id"] == case_id)
            attempt.update(exit_code=1, evidence=[evidence], cleanup={"groupGone": True,
                           "leaderReaped": True, "leaseReleaseSafe": True, "signals": []})
            cases.append({"id": case_id, "failure_evidence": evidence,
                          "source_model": observations, "save_reopen": [dict(observations[0], kind="save-reopen")]})
        self.packet["attempts"] = self.artifact("attempts.json", self.attempts)
        self.named = {"source_manifest_sha256": self.source["sha256"],
                      "attempts_sha256": self.packet["attempts"]["sha256"], "cases": cases}
        self.rebind_named_non_successes()

    def rebind_named_non_successes(self) -> None:
        facts = self.artifact("named-non-successes.json", self.named)
        self.packet["named_non_successes"] = facts
        self.packet["non_success_admission"] = self.artifact("non-success-admission.json", {
            "disposition_sha256": facts["sha256"], "source_manifest_sha256": self.source["sha256"],
            "attempts_sha256": self.packet["attempts"]["sha256"], "status": "admitted"})

    def test_named_non_successes_preserve_denominator_without_success_credit(self) -> None:
        self.declare_named_non_successes()
        result = workflow.compatibility_report(self.packet)
        self.assertEqual(result["total"]["unexpected_failure_ids"], [])
        self.assertEqual(result["total"]["deliberate_divergence"], 5)
        self.assertEqual(result["denominator"], 100)
        self.assertEqual(result["total"]["correct_file"], 0)
        self.assertIsNone(result["full_acceptance_percent"])
        self.qualify()
        for row in self.facts["cases"]:
            if row["id"] in {"W-AREA-19", "P-AREA-02", "P-AREA-14"}:
                row["status"] = "unqualified"
        self.rebind_qualification()
        result = workflow.compatibility_report(self.packet)
        self.assertEqual(result["full_acceptance_percent"], 95)
        self.assertTrue(result["threshold_met"])
        for row in self.facts["cases"]:
            if row["id"] in {f"W-BASE-{i:02}" for i in range(1, 6)}:
                row["status"] = "unqualified"
        self.rebind_qualification()
        self.assertTrue(workflow.compatibility_report(self.packet)["threshold_met"])
        self.assertEqual(workflow.compatibility_report(self.packet)["full_acceptance_percent"], 90)
        next(row for row in self.facts["cases"] if row["id"] == "W-BASE-06")["status"] = "unqualified"
        self.rebind_qualification()
        self.assertFalse(workflow.compatibility_report(self.packet)["threshold_met"])
        del self.facts["hard_gates"]["W-LIFE-07"]
        self.rebind_qualification()
        with self.assertRaisesRegex(ValueError, "hard gates"):
            workflow.compatibility_report(self.packet)

    def test_named_non_successes_require_candidate_admission_and_concrete_companions(self) -> None:
        for change in ("source", "attempts", "arbitrary", "duplicate", "source-model", "save-reopen", "boolean", "scope", "unadmitted", "missing-admission", "wrong-log"):
            with self.subTest(change=change):
                self.declare_named_non_successes()
                if change in ("source", "attempts"):
                    self.named[f"{change if change == 'attempts' else 'source_manifest'}_sha256"] = "f" * 64
                elif change == "arbitrary":
                    self.named["cases"][0]["id"] = "W-BASE-01"
                elif change == "duplicate":
                    self.named["cases"].append(self.named["cases"][0])
                elif change in ("source-model", "save-reopen"):
                    del self.named["cases"][0][change.replace("-", "_")]
                elif change == "boolean":
                    self.named["cases"][0]["source_model"] = [{"observation": True}]
                elif change == "scope":
                    self.named["cases"][0]["source_model"] = self.named["cases"][0]["save_reopen"]
                elif change == "wrong-log":
                    self.named["cases"][0]["failure_evidence"] = self.evidence
                self.rebind_named_non_successes()
                if change == "unadmitted":
                    value = json.loads(Path(self.packet["non_success_admission"]["path"]).read_text())
                    value["status"] = "pending"
                    self.packet["non_success_admission"] = self.artifact("non-success-admission.json", value)
                elif change == "missing-admission":
                    del self.packet["non_success_admission"]
                with self.assertRaises((ValueError, KeyError)):
                    workflow.compatibility_report(self.packet)

    def test_named_non_successes_cannot_hide_earlier_provider_or_process_failures(self) -> None:
        for change in ("early-provider", "wrong-line", "wrong-script", "wrong-assertion", "timeout", "signal", "cleanup", "success"):
            with self.subTest(change=change):
                self.declare_named_non_successes()
                row = next(value for value in self.named["cases"] if value["id"] == "P-AREA-14")
                attempt = next(value for value in self.attempts if value["id"] == row["id"])
                reference = row["failure_evidence"]
                path = Path(reference["path"])
                text = path.read_text()
                if change == "early-provider":
                    text = 'Traceback (most recent call last):\n  File "/frozen/scripts/P-AREA-14.py", line 11, in <module>\n    shape.alt_text="Description"\nAttributeError: Shape has no alt_text\n'
                elif change == "wrong-line":
                    text = text.replace("line 17", "line 11")
                elif change == "wrong-script":
                    text = text.replace("P-AREA-14.py", "P-AREA-13.py")
                elif change == "wrong-assertion":
                    text = text.replace("assert nv.get('descr')", "assert another.get('descr')")
                elif change == "timeout":
                    attempt["timed_out"] = True
                elif change == "signal":
                    attempt["cleanup"]["signals"] = ["SIGTERM"]
                elif change == "cleanup":
                    attempt["cleanup"]["groupGone"] = False
                elif change == "success":
                    attempt["exit_code"] = 0
                path.write_text(text)
                reference["sha256"] = hashlib.sha256(path.read_bytes()).hexdigest()
                self.packet["attempts"] = self.artifact("attempts.json", self.attempts)
                self.named["attempts_sha256"] = self.packet["attempts"]["sha256"]
                self.rebind_named_non_successes()
                with self.assertRaisesRegex(ValueError, "named non-success"):
                    workflow.compatibility_report(self.packet)

    def test_named_non_successes_never_qualify_failed_cases_or_waive_native_gates(self) -> None:
        self.declare_named_non_successes()
        self.qualify()
        with self.assertRaisesRegex(ValueError, "failed or divergent"):
            workflow.compatibility_report(self.packet)
        for row in self.facts["cases"]:
            if row["id"] in {"W-AREA-19", "P-AREA-02", "P-AREA-14"}:
                row["status"] = "unqualified"
        self.facts["hard_gates"]["P-AREA-10"]["status"] = "pending"
        self.rebind_qualification()
        result = workflow.compatibility_report(self.packet)
        self.assertIsNone(result["full_acceptance_percent"])
        self.assertFalse(result["threshold_met"])

    def test_corrective_word_child_is_a_mandatory_provider(self) -> None:
        self.packet["dependencies"].pop("F-X211d", None)
        with self.assertRaisesRegex(ValueError, "dependency identities"):
            workflow.compatibility_report(self.packet)
        self.packet["dependencies"]["F-X211d"] = self.evidence
        self.assertEqual(workflow.compatibility_report(self.packet)["denominator"], 100)

    def test_full_qualification_requires_explicit_admitted_status(self) -> None:
        for status in ("pending", None):
            with self.subTest(status=status):
                self.qualify()
                value = json.loads(Path(self.packet["qualification_admission"]["path"]).read_text())
                if status is None:
                    del value["status"]
                else:
                    value["status"] = status
                self.packet["qualification_admission"] = self.artifact("admission.json", value)
                with self.assertRaisesRegex(ValueError, "qualification is not admitted"):
                    workflow.compatibility_report(self.packet)


if __name__ == "__main__":
    unittest.main()
