#!/usr/bin/env python
"""
reorganize.py - turns the flat project into a proper Python package. Safe by design.

    python reorganize.py               DRY RUN (default): builds everything in a temp folder, checks it,
                                       prints exactly what would change. Writes NOTHING in your project.
    python reorganize.py --apply       1) zip backup  2) move files + rewrite imports  3) smoke tests
                                       If anything fails it restores your files from the zip by itself.
    python reorganize.py --rollback _backups\\<file>.zip     put the old flat layout back

Run it from the project root (the folder that has cli.py), with your venv active, and STOP the
web server (uvicorn) first. Your .env, data/ (knowledge base, jobs, vector cache) and the RFP PDF are not touched.

New layout
    cli.py, main.py                thin launchers: `python cli.py ...` and `uvicorn main:app` still work
    rfp_sys/                       the package
        config.py
        cli.py
        __main__.py                also: python -m rfp_sys ...
        core/       llm, project, manifest, health
        pipeline/   ingest, chunk, index, retrieval, extract, sources
        proposal/   proposal, generate, validate, docx_tools, kb
        api/        main (FastAPI), frontend.html
    resources/proposal_structure.json
    tools/scan_project.py
"""
from __future__ import annotations

import argparse
import ast
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path.cwd().resolve()
PKG = "rfp_sys"

# old file (project root)  ->  new location
MOVES = {
    "config.py":               f"{PKG}/config.py",
    "cli.py":                  f"{PKG}/cli.py",
    "llm.py":                  f"{PKG}/core/llm.py",
    "project.py":              f"{PKG}/core/project.py",
    "manifest.py":             f"{PKG}/core/manifest.py",
    "health.py":               f"{PKG}/core/health.py",
    "ingest.py":               f"{PKG}/pipeline/ingest.py",
    "chunk.py":                f"{PKG}/pipeline/chunk.py",
    "index.py":                f"{PKG}/pipeline/index.py",
    "retrieval.py":            f"{PKG}/pipeline/retrieval.py",
    "extract.py":              f"{PKG}/pipeline/extract.py",
    "sources.py":              f"{PKG}/pipeline/sources.py",
    "proposal.py":             f"{PKG}/proposal/proposal.py",
    "generate.py":             f"{PKG}/proposal/generate.py",
    "validate.py":             f"{PKG}/proposal/validate.py",
    "docx_tools.py":           f"{PKG}/proposal/docx_tools.py",
    "kb.py":                   f"{PKG}/proposal/kb.py",
    "main.py":                 f"{PKG}/api/main.py",
    "frontend.html":           f"{PKG}/api/frontend.html",
    "proposal_structure.json": "resources/proposal_structure.json",
    "scan_project.py":         "tools/scan_project.py",
}
# module name -> dotted path (only the python modules)
MODMAP = {Path(o).stem: n[:-3].replace("/", ".") for o, n in MOVES.items() if o.endswith(".py")
          and o not in ("scan_project.py",)}
PACKAGE_DIRS = [f"{PKG}", f"{PKG}/core", f"{PKG}/pipeline", f"{PKG}/proposal", f"{PKG}/api"]
ALLOWED_ROOT_PY = {"reorganize.py", "scan_project.py"}
BACKUP_SKIP_DIRS = {"venv", ".venv", "env", "__pycache__", ".git", "_backups", "node_modules", ".mypy_cache"}

INIT_DOC = {
    PKG: "RFP -> technical proposal generator.",
    f"{PKG}/core": "Shared plumbing: LLM client, job folders, manifest, health checks.",
    f"{PKG}/pipeline": "RFP processing stages: ingest, chunk, index, retrieve, extract requirements.",
    f"{PKG}/proposal": "Proposal building: routing, generation, validation, DOCX and the approved knowledge base.",
    f"{PKG}/api": "FastAPI server and the web dashboard.",
}

THIN_CLI = '''"""Launcher kept so `python cli.py ...` works exactly as before. The code is in rfp_sys/cli.py."""
import sys

from rfp_sys.cli import main

if __name__ == "__main__":
    sys.exit(main())
'''
THIN_MAIN = '''"""Launcher kept so `uvicorn main:app` and `python main.py` work as before. The code is in rfp_sys/api/main.py."""
from rfp_sys.api.main import app  # noqa: F401

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("rfp_sys.api.main:app", host="127.0.0.1", port=8000, reload=False)
'''
DUNDER_MAIN = '''"""python -m rfp_sys <command> ... (same as python cli.py <command> ...)"""
import sys

from rfp_sys.cli import main

sys.exit(main())
'''


class Fail(Exception):
    pass


# --------------------------------------------------------------------------- text helpers
def read(p: Path) -> tuple[str, bool]:
    raw = p.read_bytes().decode("utf-8")
    bom = raw.startswith("﻿")
    return (raw[1:] if bom else raw), bom


def write(p: Path, text: str, bom: bool = False) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes((("﻿" if bom else "") + text).encode("utf-8"))


def sub_once(text: str, pattern: str, repl: str, what: str, flags=re.M) -> str:
    new, n = re.subn(pattern, repl, text, flags=flags)
    if n != 1:
        raise Fail(f"{what}: expected exactly 1 match, found {n}. The file differs from what I scanned - "
                   f"send me this file.")
    return new


# --------------------------------------------------------------------------- import rewriting
def rewrite_imports(text: str, fname: str, log: list) -> str:
    tree = ast.parse(text)
    lines = text.splitlines(keepends=True)
    edits: dict[int, str] = {}          # 0-based line -> replacement text (may be several lines)
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            top = node.module.split(".")[0]
            if top not in MODMAP:
                continue
            if node.module != top:
                raise Fail(f"{fname}:{node.lineno}: sub-module import '{node.module}' not supported")
            old = lines[node.lineno - 1]
            new = re.sub(rf"^(\s*from\s+){re.escape(top)}(\s+import\b)", rf"\g<1>{MODMAP[top]}\g<2>", old, count=1)
            if new == old:
                raise Fail(f"{fname}:{node.lineno}: could not rewrite: {old.strip()}")
            edits[node.lineno - 1] = new
            log.append((fname, node.lineno, old.strip(), new.strip()))
        elif isinstance(node, ast.Import):
            if not any(a.name.split(".")[0] in MODMAP for a in node.names):
                continue
            if node.lineno != node.end_lineno:
                raise Fail(f"{fname}:{node.lineno}: multi-line 'import' not supported")
            old = lines[node.lineno - 1]
            body = old.rstrip("\r\n")
            nl = old[len(body):] or "\n"
            m = re.match(r"^(\s*)import\s+([^#;]+?)\s*(#.*)?$", body)
            if not m or ";" in body:
                raise Fail(f"{fname}:{node.lineno}: unusual import line: {body.strip()}")
            indent, comment = m.group(1), (("  " + m.group(3)) if m.group(3) else "")
            out, plain = [], []
            for a in node.names:
                top = a.name.split(".")[0]
                if top in MODMAP:
                    if a.name != top:
                        raise Fail(f"{fname}:{node.lineno}: 'import {a.name}' not supported")
                    parent, leaf = MODMAP[top].rsplit(".", 1)
                    out.append(f"{indent}from {parent} import {leaf}" + (f" as {a.asname}" if a.asname else ""))
                else:
                    plain.append(a.name + (f" as {a.asname}" if a.asname else ""))
            if plain:
                out.insert(0, f"{indent}import {', '.join(plain)}")
            out[-1] += comment
            new = nl.join(out) + nl
            edits[node.lineno - 1] = new
            log.append((fname, node.lineno, body.strip(), " | ".join(s.strip() for s in out)))
    for i in sorted(edits, reverse=True):
        lines[i] = edits[i]
    return "".join(lines)


# --------------------------------------------------------------------------- building the new tree
def build_stage(stage: Path) -> dict:
    """Create the whole new layout in `stage`. Returns info for the report."""
    info = {"edits": [], "path_edits": [], "moved": [], "warnings": []}
    # sanity on the project
    for o in ("cli.py", "main.py", "proposal.py", "config.py"):
        if not (ROOT / o).exists():
            raise Fail(f"{o} not found in {ROOT} - run this from the project root.")
    if (ROOT / PKG).exists():
        raise Fail(f"'{PKG}/' already exists - the project looks already reorganized.")
    unknown = sorted(p.name for p in ROOT.glob("*.py") if p.name not in MOVES and p.name not in ALLOWED_ROOT_PY)
    if unknown:
        raise Fail("these .py files in the project root are not in my layout and their imports would break: "
                   + ", ".join(unknown) + "  -> tell me what they are.")

    for old, new in MOVES.items():
        src = ROOT / old
        if not src.exists():
            info["warnings"].append(f"{old} not found - skipped")
            continue
        dst = stage / new
        if old.endswith(".py") and old != "scan_project.py":
            text, bom = read(src)
            log = []
            text = rewrite_imports(text, old, log)
            info["edits"] += log
            # ---- the only path-sensitive spots (from the scan) ----
            if old == "config.py":
                text = sub_once(text, r"^ROOT = Path\(__file__\)\.resolve\(\)\.parent\s*$",
                                "ROOT = Path(__file__).resolve().parents[1]   # project root (folder holding .env, data/)",
                                "config.py ROOT")
                info["path_edits"].append("config.py: ROOT now = project root (one level above rfp_sys/)")
            if old == "kb.py":
                text = sub_once(text, r'^STRUCTURE_FILE = Path\(__file__\)\.resolve\(\)\.parent / "proposal_structure\.json"\s*$',
                                'STRUCTURE_FILE = Path(__file__).resolve().parents[2] / "resources" / "proposal_structure.json"',
                                "kb.py STRUCTURE_FILE")
                info["path_edits"].append("kb.py: STRUCTURE_FILE -> resources/proposal_structure.json")
            if old == "main.py":
                text = sub_once(text, r'uvicorn\.run\("main:app"', 'uvicorn.run("rfp_sys.api.main:app"', "main.py uvicorn string")
                if 'Path(__file__).with_name("frontend.html")' not in text:
                    raise Fail("main.py: frontend.html lookup differs from the scan")
                info["path_edits"].append('main.py: uvicorn string -> "rfp_sys.api.main:app"; frontend.html stays next to it')
            # any other use of __file__ would silently break
            if old not in ("config.py", "kb.py", "main.py") and "__file__" in text:
                raise Fail(f"{old} uses __file__ - not in the scan; send me this file.")
            write(dst, text, bom)
        else:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
        info["moved"].append((old, new))

    for d, doc in INIT_DOC.items():
        write(stage / d / "__init__.py", f'"""{doc}"""\n')
    write(stage / PKG / "__main__.py", DUNDER_MAIN)
    write(stage / "cli.py", THIN_CLI)
    write(stage / "main.py", THIN_MAIN)
    return info


# --------------------------------------------------------------------------- static checks on the stage
def top_level_names(tree: ast.Module) -> set[str]:
    names: set[str] = set()

    def walk(body):
        for n in body:
            if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                names.add(n.name)
            elif isinstance(n, ast.Assign):
                for t in n.targets:
                    for x in ast.walk(t):
                        if isinstance(x, ast.Name):
                            names.add(x.id)
            elif isinstance(n, (ast.AnnAssign, ast.AugAssign)) and isinstance(n.target, ast.Name):
                names.add(n.target.id)
            elif isinstance(n, ast.Import):
                for a in n.names:
                    names.add((a.asname or a.name).split(".")[0])
            elif isinstance(n, ast.ImportFrom):
                for a in n.names:
                    names.add(a.asname or a.name)
            elif isinstance(n, (ast.If, ast.Try, ast.With, ast.For, ast.While)):
                for f in ("body", "orelse", "finalbody"):
                    walk(getattr(n, f, []) or [])
                for h in getattr(n, "handlers", []) or []:
                    walk(h.body)
    walk(tree.body)
    return names


def static_check(stage: Path) -> list[str]:
    problems = []
    pyfiles = sorted(stage.rglob("*.py"))
    for p in pyfiles:
        try:
            compile(read(p)[0], str(p), "exec")
        except SyntaxError as e:
            problems.append(f"does not compile: {p.relative_to(stage)}: {e.msg} (line {e.lineno})")
    defs = {}
    for p in pyfiles:
        try:
            defs[p.relative_to(stage).as_posix()] = top_level_names(ast.parse(read(p)[0]))
        except SyntaxError:
            pass
    for p in pyfiles:
        rel = p.relative_to(stage).as_posix()
        try:
            tree = ast.parse(read(p)[0])
        except SyntaxError:
            continue
        for n in ast.walk(tree):
            if isinstance(n, ast.ImportFrom) and n.level == 0 and n.module:
                top = n.module.split(".")[0]
                if top in MODMAP:
                    problems.append(f"{rel}:{n.lineno}: still imports the old flat module '{n.module}'")
                if top != PKG:
                    continue
                f = stage / (n.module.replace(".", "/") + ".py")
                pkg = stage / n.module.replace(".", "/") / "__init__.py"
                if not f.exists() and not pkg.exists():
                    problems.append(f"{rel}:{n.lineno}: '{n.module}' does not exist in the new layout")
                    continue
                key = (n.module.replace(".", "/") + ".py") if f.exists() else (n.module.replace(".", "/") + "/__init__.py")
                for a in n.names:
                    if a.name == "*":
                        continue
                    sub = stage / (n.module.replace(".", "/") + "/" + a.name + ".py")
                    if a.name not in defs.get(key, set()) and not sub.exists():
                        problems.append(f"{rel}:{n.lineno}: '{a.name}' not found in {n.module}")
            elif isinstance(n, ast.Import):
                for a in n.names:
                    if a.name.split(".")[0] in MODMAP:
                        problems.append(f"{rel}:{n.lineno}: still has 'import {a.name}' (old flat module)")
    return problems


# --------------------------------------------------------------------------- backup / commit / rollback
def make_backup() -> Path:
    bdir = ROOT / "_backups"
    bdir.mkdir(exist_ok=True)
    zp = bdir / f"before_reorganize_{dt.datetime.now():%Y%m%d-%H%M%S}.zip"
    n = 0
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for dp, dn, fn in os.walk(ROOT):
            dn[:] = [d for d in dn if d not in BACKUP_SKIP_DIRS]
            for f in fn:
                p = Path(dp) / f
                z.write(p, p.relative_to(ROOT).as_posix())
                n += 1
    with zipfile.ZipFile(zp) as z:
        bad = z.testzip()
        if bad:
            raise Fail(f"backup zip is corrupt at {bad}")
        if len(z.namelist()) != n:
            raise Fail("backup zip file count mismatch")
    print(f"  backup: {zp}  ({n} files, {zp.stat().st_size/1e6:.1f} MB, verified)")
    return zp


def rollback(zp: Path) -> None:
    print(f"Restoring from {zp} ...")
    for d in (PKG, "resources", "tools"):
        shutil.rmtree(ROOT / d, ignore_errors=True)
    with zipfile.ZipFile(zp) as z:
        names = set(z.namelist())
        for old in MOVES:
            if old in names:
                z.extract(old, ROOT)          # overwrites the thin cli.py / main.py too
    print("  old flat layout restored (cli.py, main.py, proposal.py ... back in the project root).")


def commit(stage: Path, info: dict) -> None:
    for old, new in info["moved"]:
        d = ROOT / new
        d.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(stage / new, d)
    for d in INIT_DOC:
        shutil.copy2(stage / d / "__init__.py", ROOT / d / "__init__.py")
    shutil.copy2(stage / PKG / "__main__.py", ROOT / PKG / "__main__.py")
    for old, _ in info["moved"]:
        if old not in ("cli.py", "main.py"):
            (ROOT / old).unlink()
    shutil.copy2(stage / "cli.py", ROOT / "cli.py")       # thin launchers replace the old files last
    shutil.copy2(stage / "main.py", ROOT / "main.py")
    shutil.rmtree(ROOT / "__pycache__", ignore_errors=True)


# --------------------------------------------------------------------------- smoke tests (real interpreter)
def run_py(code_or_args, *, code=True, timeout=180):
    cmd = [sys.executable] + (["-c", code_or_args] if code else code_or_args)
    r = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, timeout=timeout)
    return r.returncode, (r.stdout + r.stderr).strip()


def smoke(modules: list[str]) -> tuple[list[str], list[str]]:
    fails, warns = [], []
    rc, out = run_py(
        "import rfp_sys.config as c, pathlib, sys\n"
        "from rfp_sys.proposal import kb\n"
        "root=pathlib.Path(c.ROOT).resolve()\n"
        f"assert root==pathlib.Path({str(ROOT)!r}).resolve(), 'ROOT is '+str(root)\n"
        "assert kb.STRUCTURE_FILE.exists(), 'missing '+str(kb.STRUCTURE_FILE)\n"
        "print('ROOT ok; jobs_dir =', c.SETTINGS.jobs_dir, '; kb_dir =', c.SETTINGS.kb_dir)")
    (print("  OK  paths:", out.splitlines()[-1]) if rc == 0 else fails.append(f"paths: {out[-400:]}"))
    for m in modules:
        rc, out = run_py(f"import {m}")
        if rc == 0:
            print(f"  OK  import {m}")
            continue
        tail = out.splitlines()[-1] if out else ""
        mm = re.search(r"No module named '([^']+)'", tail)
        if mm and not mm.group(1).startswith(PKG):
            warns.append(f"import {m}: third-party package '{mm.group(1)}' missing in this Python ({tail})")
            print(f"  --  import {m}: missing package {mm.group(1)} (not caused by the reorganizing)")
        else:
            fails.append(f"import {m}: {tail}")
            print(f"  FAIL import {m}: {tail}")
    rc, out = run_py(["cli.py", "--help"], code=False)
    (print("  OK  python cli.py --help") if rc == 0 else fails.append(f"cli.py --help: {out[-300:]}"))
    rc, out = run_py(["cli.py", "jobs"], code=False)
    (print("  OK  python cli.py jobs") if rc == 0 else fails.append(f"cli.py jobs: {out[-300:]}"))
    rc, out = run_py("from main import app\nimport pathlib, rfp_sys.api.main as m\n"
                     "assert (pathlib.Path(m.__file__).with_name('frontend.html')).exists(), 'frontend.html missing'\n"
                     "print(len(app.routes), 'routes')")
    if rc == 0:
        print("  OK  uvicorn main:app loads,", out.splitlines()[-1], ", frontend.html found")
    else:
        mm = re.search(r"No module named '([^']+)'", out)
        if mm and not mm.group(1).startswith(PKG):
            warns.append(f"main:app: package '{mm.group(1)}' missing in this Python")
        else:
            fails.append(f"main:app: {out[-300:]}")
    return fails, warns


# --------------------------------------------------------------------------- reporting
def show_plan(info: dict) -> None:
    print("\nFILES THAT MOVE")
    for old, new in info["moved"]:
        print(f"  {old:26} -> {new}")
    print("\n  new: cli.py and main.py (thin launchers), rfp_sys/__main__.py, 5 x __init__.py")
    print(f"\nIMPORTS REWRITTEN ({len(info['edits'])})")
    for f, ln, old, new in info["edits"]:
        print(f"  {f}:{ln}\n      {old}\n   -> {new}")
    print("\nPATH FIXES")
    for s in info["path_edits"]:
        print("  " + s)
    for w in info["warnings"]:
        print("  warning:", w)


def show_tree() -> None:
    print("\nNEW STRUCTURE")
    for d in ("", PKG, f"{PKG}/core", f"{PKG}/pipeline", f"{PKG}/proposal", f"{PKG}/api", "resources", "tools"):
        base = ROOT / d
        items = sorted(p.name for p in base.iterdir() if p.is_file() and p.suffix in (".py", ".html", ".json", ".example", ".txt", ".env", ""))
        if d == "":
            items = [i for i in items if not i.startswith("project_scan") and not i.endswith(".pdf")]
        print(f"  {(d or '.') + '/':24} " + "  ".join(items))
    print(f"  {'data/':24} (unchanged: knowledge_base/, jobs/, .vector_cache.pkl)")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true", help="really do it (default is a dry run)")
    ap.add_argument("--rollback", metavar="ZIP", help="restore the old layout from a backup zip")
    a = ap.parse_args()
    print(f"Project: {ROOT}")
    if a.rollback:
        rollback(Path(a.rollback))
        return 0

    stage = Path(tempfile.mkdtemp(prefix="reorg_stage_"))
    try:
        info = build_stage(stage)
        problems = static_check(stage)
        show_plan(info)
        if problems:
            print("\nCHECK FAILED - nothing was changed:")
            for p in problems:
                print("  -", p)
            return 1
        print(f"\nSTATIC CHECK OK: all files compile, every rewritten import resolves to an existing "
              f"module and name, no old flat import is left.")
        if not a.apply:
            print("\nDRY RUN - nothing in your project was changed.")
            print("To do it:  python reorganize.py --apply")
            return 0

        print("\nAPPLYING")
        zp = make_backup()
        try:
            commit(stage, info)
            print("  files moved and imports rewritten")
            print("\nSMOKE TESTS (real Python, your venv)")
            mods = sorted({n[:-3].replace("/", ".") for _, n in info["moved"] if n.endswith(".py") and n.startswith(PKG + "/")})
            fails, warns = smoke(mods)
            if fails:
                raise Fail("smoke test failed:\n    " + "\n    ".join(fails))
        except Exception as e:
            print(f"\nFAILED: {e}")
            rollback(zp)
            print("Your project is back as it was. Send me the message above.")
            return 1
        show_tree()
        for w in warns:
            print("  note:", w)
        print(f"\nDONE. Backup: {zp}")
        print("Use as before:  python cli.py check   |   uvicorn main:app --port 8000   |   python -m rfp_sys jobs")
        print(f"To undo:        python reorganize.py --rollback \"{zp}\"")
        return 0
    except Fail as e:
        print(f"\nSTOPPED - nothing was changed: {e}")
        return 1
    finally:
        shutil.rmtree(stage, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
