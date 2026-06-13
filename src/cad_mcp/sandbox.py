"""AST-whitelist sandbox for executing LLM-generated build123d code.

We run model-authored Python. That is a real RCE surface, so before *any*
execution we statically reject the dangerous constructs (arbitrary imports,
eval/exec/compile, file/network access, dunder escapes). Only build123d, the
parts library, and a small numeric stdlib subset are reachable.

This is a deny-by-default static gate, NOT a security boundary by itself. A
determined attacker who finds an AST gap still runs in-process. The brainstorm's
risk table calls for OS-level isolation (separate worker, timeout, no net) as a
second layer; that is a documented TODO below. For the MVP single-user/local
case the AST gate plus a restricted builtins namespace is the pragmatic floor.

Design choice: a *whitelist* of allowed import roots, not a blacklist of bad
names. Blacklists silently fail open when a new escape appears; whitelists fail
closed (an unknown import is rejected, loudly).
"""

from __future__ import annotations

import ast

# Import roots the generated code may pull in. Everything else is rejected.
ALLOWED_IMPORT_ROOTS: frozenset[str] = frozenset(
    {
        "build123d",
        "bd_warehouse",  # optional standard-parts lib; harmless if not installed
        "math",
        "cmath",
        "statistics",
        "random",
        "itertools",
        "functools",
    }
)

# Names we refuse to let the code reference at all. eval/exec/compile defeat the
# AST gate; open/__import__ reach the filesystem/import machinery; the rest are
# common escape hatches. Dunder attribute access (__globals__, __class__, ...) is
# blocked separately below because it is the classic sandbox-escape vector.
FORBIDDEN_NAMES: frozenset[str] = frozenset(
    {
        "eval",
        "exec",
        "compile",
        "open",
        "__import__",
        "input",
        "breakpoint",
        "globals",
        "locals",
        "vars",
        "getattr",  # blocks getattr(obj, "__globals__") dynamic-attr escapes
        "setattr",
        "delattr",
        "memoryview",
    }
)


class SandboxViolation(Exception):
    """Raised when generated code uses a construct outside the whitelist.

    Carries the offending source line so the failure is actionable (the LLM can
    read it and self-correct), per the brainstorm's render/metrics feedback loop.
    """


class _Validator(ast.NodeVisitor):
    """Walks the AST once and raises SandboxViolation on the first bad node."""

    def _reject(self, node: ast.AST, reason: str) -> None:
        line = getattr(node, "lineno", "?")
        raise SandboxViolation(f"Line {line}: {reason}")

    def visit_Import(self, node: ast.Import) -> None:
        for alias in node.names:
            root = alias.name.split(".")[0]
            if root not in ALLOWED_IMPORT_ROOTS:
                self._reject(node, f"import of '{alias.name}' is not allowed")
        self.generic_visit(node)

    def visit_ImportFrom(self, node: ast.ImportFrom) -> None:
        # node.module is None for `from . import x` (relative) -> reject outright.
        root = (node.module or "").split(".")[0]
        if root not in ALLOWED_IMPORT_ROOTS:
            self._reject(node, f"import from '{node.module}' is not allowed")
        self.generic_visit(node)

    def visit_Name(self, node: ast.Name) -> None:
        if node.id in FORBIDDEN_NAMES:
            self._reject(node, f"use of '{node.id}' is not allowed")
        self.generic_visit(node)

    def visit_Attribute(self, node: ast.Attribute) -> None:
        # Block dunder attribute access (obj.__globals__, obj.__class__, ...),
        # the standard route out of a builtins-restricted sandbox.
        if node.attr.startswith("__") and node.attr.endswith("__"):
            self._reject(node, f"access to dunder attribute '{node.attr}' is not allowed")
        self.generic_visit(node)


def validate(code: str) -> None:
    """Statically validate code; raise SandboxViolation if it is not allowed.

    Raises SyntaxError (untouched) if the code does not parse — the caller turns
    that into an actionable error too.
    """
    tree = ast.parse(code)
    _Validator().visit(tree)


def _safe_builtins() -> dict[str, object]:
    """A trimmed builtins namespace: keep ergonomic constructors/iterators,
    drop anything that touches I/O, import, or code execution.

    We start from the real builtins and remove FORBIDDEN_NAMES rather than
    enumerate an allow-list, so ordinary names (range, len, enumerate, list,
    abs, round, min, max, zip, ...) keep working for parametric loops without a
    maintenance burden. The AST gate above already rejected the dangerous names
    at parse time; stripping them here is defence in depth at run time.
    """
    import builtins

    allowed = {
        name: getattr(builtins, name)
        for name in dir(builtins)
        if name not in FORBIDDEN_NAMES
    }
    return allowed


def execute(code: str) -> object:
    """Validate then execute build123d code; return the resulting part.

    Contract for generated code: bind the final solid to a variable named
    ``result`` (a build123d Part / Solid / Compound). We return that object.

    Fails loud: a missing ``result`` is a ValueError, a sandbox violation or
    syntax error propagates, and any exception raised by the geometry code (bad
    fillet radius, self-intersection, ...) propagates unchanged so the caller
    can surface the real OCCT message to the LLM.
    """
    validate(code)

    # Namespace seeded with build123d's public API so generated code can use
    # `Box`, `BuildPart`, etc. without an explicit import line (matches how the
    # brainstorm's examples read), while still allowing an explicit import.
    namespace: dict[str, object] = {"__builtins__": _safe_builtins()}
    import build123d

    namespace.update(
        {name: getattr(build123d, name) for name in build123d.__all__}
    )

    exec(compile(ast.parse(code), filename="<generated_part>", mode="exec"), namespace)

    if "result" not in namespace:
        raise ValueError(
            "Generated code did not define a variable named 'result' "
            "(bind the final part to `result`)."
        )
    return namespace["result"]
