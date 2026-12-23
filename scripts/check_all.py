"""Unified verification runner for QAFrame.

Checks:
1. Python syntax across all project .py files (py_compile).
2. Windows script encodings & line endings:
   - .bat: strictly ASCII + CRLF
   - .ps1 / .iss: strictly UTF-8 with BOM + CRLF
3. Full unittest suite discovery in tests/.
"""

from __future__ import annotations

import argparse
import py_compile
import sys
import time
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
IGNORED_DIRS = {
    ".git",
    ".venv",
    "venv",
    "__pycache__",
    "build",
    "dist",
    "dist_installer",
    ".pytest_cache",
    ".mypy_cache",
}


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconf = getattr(stream, "reconfigure", None)
        if callable(reconf):
            try:
                reconf(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _iter_project_files(suffixes: tuple[str, ...]) -> list[Path]:
    found: list[Path] = []
    for path in ROOT.rglob("*"):
        if not path.is_file():
            continue
        rel_parts = path.relative_to(ROOT).parts
        if any(part in IGNORED_DIRS for part in rel_parts[:-1]):
            continue
        if path.suffix.lower() in suffixes:
            found.append(path)
    found.sort(key=lambda p: str(p.relative_to(ROOT)).lower())
    return found


def check_python_syntax() -> tuple[bool, str, list[str]]:
    py_files = _iter_project_files((".py",))
    errors: list[str] = []
    for path in py_files:
        try:
            py_compile.compile(str(path), doraise=True)
        except py_compile.PyCompileError as exc:
            rel = path.relative_to(ROOT)
            errors.append(f"{rel}: {exc.msg}")
    ok = not errors
    summary = f"{len(py_files)} .py files checked"
    return ok, summary, errors


def _has_strict_crlf(raw: bytes) -> tuple[bool, str]:
    # Strip every CRLF pair; any leftover LF or CR indicates mixed/wrong line endings.
    stripped = raw.replace(b"\r\n", b"")
    if b"\n" in stripped:
        return False, "contains LF without CR (expected CRLF)"
    if b"\r" in stripped:
        return False, "contains bare CR (expected CRLF)"
    return True, ""


def check_script_encodings() -> tuple[bool, str, list[str]]:
    bat_files = _iter_project_files((".bat",))
    utf8_bom_files = _iter_project_files((".ps1", ".iss"))
    errors: list[str] = []

    for path in bat_files:
        rel = path.relative_to(ROOT)
        raw = path.read_bytes()
        if raw.startswith(b"\xef\xbb\xbf"):
            errors.append(f"{rel}: has UTF-8 BOM (expected pure ASCII)")
        else:
            try:
                raw.decode("ascii")
            except UnicodeDecodeError as exc:
                errors.append(f"{rel}: non-ASCII byte at offset {exc.start} (expected ASCII)")
        crlf_ok, crlf_msg = _has_strict_crlf(raw)
        if not crlf_ok:
            errors.append(f"{rel}: {crlf_msg}")

    for path in utf8_bom_files:
        rel = path.relative_to(ROOT)
        raw = path.read_bytes()
        if not raw.startswith(b"\xef\xbb\xbf"):
            errors.append(f"{rel}: missing UTF-8 BOM")
        else:
            try:
                raw[3:].decode("utf-8")
            except UnicodeDecodeError as exc:
                errors.append(f"{rel}: invalid UTF-8 after BOM at offset {exc.start}")
        crlf_ok, crlf_msg = _has_strict_crlf(raw)
        if not crlf_ok:
            errors.append(f"{rel}: {crlf_msg}")

    total = len(bat_files) + len(utf8_bom_files)
    summary = f"{len(bat_files)} .bat + {len(utf8_bom_files)} .ps1/.iss checked ({total} total)"
    return not errors, summary, errors


def run_unit_tests(verbosity: int = 2) -> tuple[bool, str, list[str]]:
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    loader = unittest.defaultTestLoader
    suite = loader.discover(
        start_dir=str(ROOT / "tests"),
        pattern="test_*.py",
        top_level_dir=str(ROOT / "tests"),
    )
    runner = unittest.TextTestRunner(verbosity=verbosity, stream=sys.stdout)
    result = runner.run(suite)
    ok = result.wasSuccessful()
    summary = (
        f"ran={result.testsRun}, failures={len(result.failures)}, "
        f"errors={len(result.errors)}, skipped={len(result.skipped)}"
    )
    details: list[str] = []
    for test, _tb in result.failures:
        details.append(f"FAIL: {test.id()}")
    for test, _tb in result.errors:
        details.append(f"ERROR: {test.id()}")
    return ok, summary, details


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = argparse.ArgumentParser(description="QAFrame unified check suite")
    parser.add_argument("-q", "--quiet", action="store_true", help="Compact unittest output")
    args = parser.parse_args(argv)

    started = time.perf_counter()
    print("=" * 68)
    print("QAFrame — Unified Project Verification")
    print("=" * 68)

    stages: list[tuple[str, bool, str, list[str]]] = []

    print("\n[1/3] Checking Python syntax (py_compile)...")
    ok1, msg1, err1 = check_python_syntax()
    stages.append(("Python syntax", ok1, msg1, err1))
    print(f"  -> {'PASS' if ok1 else 'FAIL'}: {msg1}")
    for line in err1:
        print(f"     ! {line}")

    print("\n[2/3] Checking Windows script encodings (.bat / .ps1 / .iss)...")
    ok2, msg2, err2 = check_script_encodings()
    stages.append(("Script encodings", ok2, msg2, err2))
    print(f"  -> {'PASS' if ok2 else 'FAIL'}: {msg2}")
    for line in err2:
        print(f"     ! {line}")

    print("\n[3/3] Running unit tests (tests/test_*.py)...")
    ok3, msg3, err3 = run_unit_tests(verbosity=1 if args.quiet else 2)
    stages.append(("Unit tests", ok3, msg3, err3))

    elapsed = time.perf_counter() - started
    all_ok = all(s[1] for s in stages)

    print("\n" + "=" * 68)
    print("SUMMARY")
    print("=" * 68)
    for name, ok, msg, _ in stages:
        badge = "[PASS]" if ok else "[FAIL]"
        print(f"  {badge} {name:<18} — {msg}")
    print("-" * 68)
    print(f"  OVERALL: {'PASS' if all_ok else 'FAIL'} ({elapsed:.2f}s)")
    print("=" * 68)
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
