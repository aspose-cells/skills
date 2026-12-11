#!/usr/bin/env python3
"""Static verifier for the Aspose.Cells Python via Java skill.

Checks:
  * SKILL.md frontmatter (name matches the skill folder, description present).
  * Local markdown links resolve to real files.
  * Every ```python block compiles.
  * API symbols used in code blocks exist in the installed asposecells/api.pyi.

Usage:
  python scripts/verify.py                 # static checks
  python scripts/verify.py --runtime       # also run scripts/smoke_test.py
  python scripts/verify.py --strict        # treat warnings as failures

Exit code is 0 when there are no errors (and no warnings with --strict).
"""

import argparse
import ast
import importlib.util
import os
import re
import subprocess
import sys
from pathlib import Path

SKIP_DIRS = {"__pycache__", ".git", ".hg", ".svn"}
PRIMITIVES = {
    "int", "float", "str", "bool", "bytes", "list", "dict", "tuple", "set",
    "None", "Any", "object", "Iterator", "Constant",
}
BUILTINS = {
    "range", "enumerate", "len", "str", "int", "float", "bool", "print",
    "open", "list", "dict", "tuple", "set", "sum", "min", "max", "sorted",
    "isinstance", "hasattr", "getattr", "setattr", "Exception", "RuntimeError",
    "ValueError", "TypeError", "AssertionError", "zip", "abs", "repr",
}
FENCE_RE = re.compile(r"^\s*```(\w*)\s*$")
LINK_RE = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")


class Report:
    def __init__(self):
        self.errors = []
        self.warnings = []

    def error(self, where, message):
        self.errors.append("%s: %s" % (where, message))

    def warn(self, where, message):
        self.warnings.append("%s: %s" % (where, message))


def iter_markdown(root):
    for path in sorted(root.rglob("*.md")):
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        yield path


def strip_fenced_code(text):
    out = []
    in_fence = False
    for line in text.splitlines():
        if FENCE_RE.match(line):
            in_fence = not in_fence
            out.append("")
            continue
        out.append("" if in_fence else line)
    return "\n".join(out)


def parse_code_blocks(text):
    blocks = []
    in_fence = False
    lang = ""
    buf = []
    start = 0
    for lineno, line in enumerate(text.splitlines(), 1):
        match = FENCE_RE.match(line)
        if match:
            if not in_fence:
                in_fence = True
                lang = (match.group(1) or "").lower()
                buf = []
                start = lineno + 1
            else:
                blocks.append((lang, "\n".join(buf), start))
                in_fence = False
            continue
        if in_fence:
            buf.append(line)
    return blocks


def parse_frontmatter(text):
    if not text.startswith("---"):
        return None
    rest = text[3:]
    end = rest.find("\n---")
    if end < 0:
        return None
    body = rest[:end]
    data = {}
    for line in body.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        if ":" not in line:
            continue
        key, value = line.split(":", 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        data[key.strip()] = value
    return data


def check_frontmatter(root, report):
    skill = root / "SKILL.md"
    if not skill.exists():
        report.error("SKILL.md", "missing")
        return
    data = parse_frontmatter(skill.read_text(encoding="utf-8"))
    if data is None:
        report.error("SKILL.md", "missing YAML frontmatter")
        return
    name = data.get("name", "")
    if name != root.name:
        report.error(
            "SKILL.md",
            "frontmatter name %r does not match folder %r" % (name, root.name),
        )
    if not data.get("description"):
        report.error("SKILL.md", "frontmatter description is empty")
    elif len(data["description"]) < 40:
        report.warn("SKILL.md", "frontmatter description looks too short")


def check_links(root, report):
    for path in iter_markdown(root):
        text = strip_fenced_code(path.read_text(encoding="utf-8"))
        for match in LINK_RE.finditer(text):
            target = match.group(1).strip()
            if target.startswith("<") and target.endswith(">"):
                target = target[1:-1].strip()
            target = target.split(" ", 1)[0]
            if not target or target.startswith("#"):
                continue
            if re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", target):
                continue
            target = target.split("#", 1)[0]
            if not target:
                continue
            resolved = (path.parent / target).resolve()
            if not resolved.exists():
                report.error(
                    str(path.relative_to(root)),
                    "broken link: %s" % target,
                )


def check_syntax(root, report):
    for path in iter_markdown(root):
        text = path.read_text(encoding="utf-8")
        for lang, code, start in parse_code_blocks(text):
            if lang not in ("python", "py"):
                continue
            if not code.strip():
                continue
            try:
                compile(code, str(path), "exec")
            except SyntaxError as exc:
                line = start + (exc.lineno or 1) - 1
                report.error(
                    "%s:%d" % (path.relative_to(root), line),
                    "syntax error: %s" % exc.msg,
                )


def annotation_type(node):
    if node is None:
        return None
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Subscript):
        return annotation_type(node.value)
    return None


class ApiInfo:
    def __init__(self, classes, module_names, functions, all_members):
        self.classes = classes
        self.module_names = module_names
        self.functions = functions
        self.all_members = all_members

    @classmethod
    def load(cls, pyi_path):
        tree = ast.parse(pyi_path.read_text(encoding="utf-8"))
        classes = {}
        module_names = set()
        functions = set()
        for node in tree.body:
            if isinstance(node, ast.ClassDef):
                members = {}
                for item in node.body:
                    if isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef)):
                        members.setdefault(item.name, []).append(item.returns)
                    elif isinstance(item, ast.AnnAssign) and isinstance(
                        item.target, ast.Name
                    ):
                        members.setdefault(item.target.id, []).append(item.annotation)
                    elif isinstance(item, ast.Assign):
                        for target in item.targets:
                            if isinstance(target, ast.Name):
                                members.setdefault(target.id, []).append(None)
                classes[node.name] = members
                module_names.add(node.name)
            elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                functions.add(node.name)
                module_names.add(node.name)
            elif isinstance(node, ast.Assign):
                for target in node.targets:
                    if isinstance(target, ast.Name):
                        module_names.add(target.id)
            elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
                module_names.add(node.target.id)
        all_members = {}
        for class_name, members in classes.items():
            for member in members:
                all_members.setdefault(member, set()).add(class_name)
        return cls(classes, module_names, functions, all_members)

    def member_type(self, class_name, member):
        annotations = self.classes.get(class_name, {}).get(member)
        if not annotations:
            return None
        found = []
        for annotation in annotations:
            name = annotation_type(annotation)
            if name in self.classes:
                found.append(name)
        if not found:
            return None
        return found[0]


class BlockChecker:
    def __init__(self, api, report, filename, line_offset):
        self.api = api
        self.report = report
        self.filename = filename
        self.line_offset = line_offset

    def where(self, node):
        line = self.line_offset + getattr(node, "lineno", 1) - 1
        return "%s:%d" % (self.filename, line)

    def run(self, code):
        try:
            tree = ast.parse(code)
        except SyntaxError:
            return
        env = {}
        for node in ast.walk(tree):
            if isinstance(node, ast.ImportFrom) and node.module == "asposecells.api":
                for alias in node.names:
                    local = alias.asname or alias.name
                    exported = alias.name
                    if exported not in self.api.module_names:
                        self.report.error(
                            self.where(node),
                            "asposecells.api has no symbol %r" % exported,
                        )
                    else:
                        env[local] = exported
            elif isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name == "asposecells":
                        env[alias.asname or alias.name] = "module"
        for node in tree.body:
            self.walk_stmt(node, env)

    def walk_body(self, body, env):
        for node in body:
            self.walk_stmt(node, env)

    def walk_stmt(self, node, env):
        if isinstance(node, ast.Assign):
            value_type = self.infer(node.value, env)
            for target in node.targets:
                self.bind_target(target, value_type, env)
        elif isinstance(node, ast.AnnAssign):
            value_type = self.infer(node.value, env) if node.value else None
            self.bind_target(node.target, value_type, env)
        elif isinstance(node, ast.AugAssign):
            self.infer(node.value, env)
            self.infer(node.target, env)
        elif isinstance(node, ast.Expr):
            self.infer(node.value, env)
        elif isinstance(node, ast.For):
            self.infer(node.iter, env)
            elem = "int" if self._is_range(node.iter) else None
            self.bind_target(node.target, elem, env)
            self.walk_body(node.body, env)
            self.walk_body(node.orelse, env)
        elif isinstance(node, ast.While):
            self.infer(node.test, env)
            self.walk_body(node.body, env)
            self.walk_body(node.orelse, env)
        elif isinstance(node, ast.If):
            self.infer(node.test, env)
            self.walk_body(node.body, env)
            self.walk_body(node.orelse, env)
        elif isinstance(node, (ast.With, ast.AsyncWith)):
            for item in node.items:
                self.infer(item.context_expr, env)
                if item.optional_vars is not None:
                    self.bind_target(item.optional_vars, None, env)
            self.walk_body(node.body, env)
        elif isinstance(node, ast.Try):
            self.walk_body(node.body, env)
            for handler in node.handlers:
                if handler.type is not None:
                    self.infer(handler.type, env)
                if handler.name:
                    env[handler.name] = None
                self.walk_body(handler.body, env)
            self.walk_body(node.orelse, env)
            self.walk_body(node.finalbody, env)
        elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            return
        elif isinstance(node, ast.ClassDef):
            return
        elif isinstance(node, ast.Return):
            if node.value is not None:
                self.infer(node.value, env)
        elif isinstance(node, ast.Assert):
            self.infer(node.test, env)
        elif isinstance(node, ast.Raise):
            if node.exc is not None:
                self.infer(node.exc, env)
        elif isinstance(node, ast.Delete):
            for target in node.targets:
                self.infer(target, env)
        else:
            for child in ast.iter_child_nodes(node):
                if isinstance(child, ast.expr):
                    self.infer(child, env)
                elif isinstance(child, ast.stmt):
                    self.walk_stmt(child, env)

    def _is_range(self, node):
        return (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "range"
        )

    def bind_target(self, target, value_type, env):
        if isinstance(target, ast.Name):
            env[target.id] = value_type
        elif isinstance(target, (ast.Tuple, ast.List)):
            for element in target.elts:
                self.bind_target(element, None, env)

    def infer(self, node, env):
        if node is None:
            return None
        if isinstance(node, ast.Name):
            return env.get(node.id)
        if isinstance(node, ast.Constant):
            return None
        if isinstance(node, ast.Attribute):
            return self.check_attribute(node.value, node.attr, env, node)
        if isinstance(node, ast.Call):
            return self.infer_call(node, env)
        if isinstance(node, ast.Subscript):
            self.infer(node.value, env)
            self.infer(node.slice, env)
            return None
        if isinstance(node, ast.BinOp):
            self.infer(node.left, env)
            self.infer(node.right, env)
            return None
        if isinstance(node, ast.UnaryOp):
            self.infer(node.operand, env)
            return None
        if isinstance(node, ast.BoolOp):
            for value in node.values:
                self.infer(value, env)
            return None
        if isinstance(node, ast.Compare):
            self.infer(node.left, env)
            for comp in node.comparators:
                self.infer(comp, env)
            return None
        if isinstance(node, ast.IfExp):
            self.infer(node.test, env)
            self.infer(node.body, env)
            self.infer(node.orelse, env)
            return None
        if isinstance(node, (ast.List, ast.Tuple, ast.Set)):
            for element in node.elts:
                self.infer(element, env)
            return None
        if isinstance(node, ast.Dict):
            for key in node.keys:
                self.infer(key, env)
            for value in node.values:
                self.infer(value, env)
            return None
        if isinstance(node, ast.JoinedStr):
            for value in node.values:
                self.infer(value, env)
            return None
        if isinstance(node, ast.FormattedValue):
            self.infer(node.value, env)
            return None
        if isinstance(node, ast.Starred):
            self.infer(node.value, env)
            return None
        if isinstance(node, ast.Lambda):
            return None
        if isinstance(node, (ast.Await, ast.Yield, ast.YieldFrom)):
            if getattr(node, "value", None) is not None:
                self.infer(node.value, env)
            return None
        for child in ast.iter_child_nodes(node):
            if isinstance(child, ast.expr):
                self.infer(child, env)
        return None

    def infer_call(self, node, env):
        func = node.func
        if isinstance(func, ast.Name):
            name = func.id
            for arg in node.args:
                self.infer(arg, env)
            for keyword in node.keywords:
                self.infer(keyword.value, env)
            if name in self.api.classes:
                return name
            return env.get(name)
        if isinstance(func, ast.Attribute):
            result = self.check_attribute(func.value, func.attr, env, func)
            for arg in node.args:
                self.infer(arg, env)
            for keyword in node.keywords:
                self.infer(keyword.value, env)
            return result
        self.infer(func, env)
        for arg in node.args:
            self.infer(arg, env)
        return None

    def check_attribute(self, base_node, attr, env, node):
        base_type = self.infer(base_node, env)
        if base_type is None or base_type in PRIMITIVES:
            return None
        if base_type == "module":
            return None
        if base_type not in self.api.classes:
            return None
        members = self.api.classes[base_type]
        if attr not in members:
            if attr in self.api.all_members:
                self.report.warn(
                    self.where(node),
                    "%s.%s is not in the stub; found on %s (possible inheritance)"
                    % (
                        base_type,
                        attr,
                        ", ".join(sorted(self.api.all_members[attr])[:3]),
                    ),
                )
            else:
                self.report.error(
                    self.where(node),
                    "%s has no member %r" % (base_type, attr),
                )
            return None
        return self.api.member_type(base_type, attr)


def check_api(root, report):
    spec = importlib.util.find_spec("asposecells")
    if spec is None or not spec.submodule_search_locations:
        report.warn("api", "asposecells is not installed; skipping API symbol check")
        return
    pyi_path = Path(next(iter(spec.submodule_search_locations))) / "api.pyi"
    if not pyi_path.exists():
        report.warn("api", "api.pyi not found; skipping API symbol check")
        return
    api = ApiInfo.load(pyi_path)
    for path in iter_markdown(root):
        text = path.read_text(encoding="utf-8")
        for lang, code, start in parse_code_blocks(text):
            if lang not in ("python", "py"):
                continue
            if not code.strip():
                continue
            checker = BlockChecker(api, report, str(path.relative_to(root)), start)
            checker.run(code)


def run_runtime(root):
    smoke = root / "scripts" / "smoke_test.py"
    if not smoke.exists():
        print("runtime: scripts/smoke_test.py not found")
        return 1
    return subprocess.call([sys.executable, str(smoke)])


def main(argv=None):
    parser = argparse.ArgumentParser(description="Verify the skill.")
    parser.add_argument("--root", default=None, help="skill root (default: repo root)")
    parser.add_argument("--runtime", action="store_true", help="run the smoke test")
    parser.add_argument("--strict", action="store_true", help="warnings fail")
    args = parser.parse_args(argv)

    root = Path(args.root).resolve() if args.root else Path(__file__).resolve().parent.parent
    report = Report()

    check_frontmatter(root, report)
    check_links(root, report)
    check_syntax(root, report)
    check_api(root, report)

    for warning in report.warnings:
        print("WARN  " + warning)
    for error in report.errors:
        print("ERROR " + error)

    status = 0
    if report.errors or (args.strict and report.warnings):
        status = 1

    if args.runtime:
        print("runtime: running smoke test")
        runtime_status = run_runtime(root)
        if runtime_status != 0:
            status = runtime_status

    print(
        "checked %d markdown files: %d error(s), %d warning(s)"
        % (len(list(iter_markdown(root))), len(report.errors), len(report.warnings))
    )
    return status


if __name__ == "__main__":
    sys.exit(main())
