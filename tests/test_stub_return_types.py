"""The stubs must not promise chaining that the runtime doesn't do.

About 285 setters were once annotated `-> Self` while returning None, so
`ChartSeries().set_values(...).set_name(...)` type-checked and then crashed
with an AttributeError. Two independent checks keep the stubs honest:
one against the Rust source, one against the live runtime.
"""
import ast
import importlib
import re
import warnings
from pathlib import Path

import pytest

core = importlib.import_module("rvgsrust_xlsxwriter._core")
STUB = Path(core.__file__).with_name("_core.pyi")
LIB_RS = Path(__file__).resolve().parent.parent / "src" / "lib.rs"


def _stub_classes():
    return [n for n in ast.parse(STUB.read_text(encoding="utf-8")).body if isinstance(n, ast.ClassDef)]


def _returns(f):
    return ast.unparse(f.returns).strip("'\"") if f.returns is not None else None


@pytest.mark.skipif(not LIB_RS.exists(), reason="Rust source not shipped (sdist/installed test run)")
def test_stub_return_annotations_match_rust_signatures():
    src = LIB_RS.read_text(encoding="utf-8")
    rust = {}
    for m in re.finditer(r"#\[pymethods\]\s*impl\s+(\w+)\s*\{", src):
        i, d = m.end(), 1
        while d and i < len(src):
            d += (src[i] == "{") - (src[i] == "}")
            i += 1
        for f in re.finditer(
            r"\n    (?:pub )?fn (\w+)\s*(?:<[^>]*>)?\(([^{;]*?)\)\s*(->\s*([^{]+?))?\s*\{",
            src[m.end():i], re.S,
        ):
            name, ret = f.group(1), (f.group(4) or "").strip()
            if name in ("py_new", "new") or name.startswith("__"):
                continue
            rust.setdefault(m.group(1), {})[name] = (
                "None" if (not ret or ret in ("PyResult<()>", "()")) else
                "self" if ("PyRefMut" in ret or "Self" in ret) else "value"
            )
    wrong = []
    for c in _stub_classes():
        for f in c.body:
            if isinstance(f, ast.FunctionDef) and _returns(f) == c.name \
                    and rust.get(c.name, {}).get(f.name) == "None":
                wrong.append(f"{c.name}.{f.name}")
    assert not wrong, f"stub says returns {{self}} but the Rust method returns None: {wrong[:15]}"


def test_stub_return_annotations_match_runtime_behaviour():
    tree = ast.parse(STUB.read_text(encoding="utf-8"))
    literals = {}
    for n in tree.body:
        if isinstance(n, ast.Assign) and isinstance(n.value, ast.Subscript) \
                and ast.unparse(n.value.value).endswith("Literal"):
            s = n.value.slice
            vals = ast.literal_eval(ast.Tuple(elts=s.elts, ctx=ast.Load())) if isinstance(s, ast.Tuple) else (ast.literal_eval(s),)
            literals[n.targets[0].id] = vals[0]

    def sample(a):
        t = ast.unparse(a.annotation).strip("'\"") if a.annotation else "str"
        if t in literals:
            return literals[t]
        return {"int": 1, "float": 1.0, "bool": True, "str": "Sheet1!$A$1:$A$3"}.get(t, "SKIP")

    checked, wrong = 0, []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for c in _stub_classes():
            cls = getattr(core, c.name, None)
            for f in c.body:
                if not isinstance(f, ast.FunctionDef) or f.name.startswith("_"):
                    continue
                ret = _returns(f)
                if ret not in ("None", c.name):
                    continue
                args = [sample(a) for a in f.args.args[1:]]
                if "SKIP" in args:
                    continue
                try:
                    obj = cls()
                    result = getattr(obj, f.name)(*args)
                except Exception:
                    continue  # needs a real object/valid state; covered by the source check
                checked += 1
                if (ret == "None" and result is not None) or (ret == c.name and result is not obj):
                    wrong.append(f"{c.name}.{f.name} -> {type(result).__name__}")
    assert checked > 100, "probe skipped too much to be meaningful"
    assert not wrong, wrong[:15]


def test_every_name_in___all___is_declared_in_the_package_stub():
    """`from rvgsrust_xlsxwriter import Shape` worked at runtime but failed
    type checking because the name was missing from __init__.pyi."""
    pkg = importlib.import_module("rvgsrust_xlsxwriter")
    tree = ast.parse(STUB.with_name("__init__.pyi").read_text(encoding="utf-8"))
    declared = set()
    for n in tree.body:
        if isinstance(n, ast.ImportFrom):
            declared |= {a.asname or a.name for a in n.names}
        elif isinstance(n, (ast.FunctionDef, ast.ClassDef)):
            declared.add(n.name)
        elif isinstance(n, ast.Assign):
            declared |= {t.id for t in n.targets if isinstance(t, ast.Name)}
    missing = sorted(set(pkg.__all__) - declared)
    assert not missing, f"exported at runtime but missing from __init__.pyi: {missing}"


def test_every_stub_class_exists_at_runtime():
    tree = ast.parse(STUB.read_text(encoding="utf-8"))
    missing = [n.name for n in tree.body if isinstance(n, ast.ClassDef) and not hasattr(core, n.name)]
    assert not missing, missing
