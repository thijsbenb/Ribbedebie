from pathlib import Path
import ast
import argparse
import sys

TARGET = Path(r"C:\Users\thijs\garmin-project\scripts\06_build_streamlit_dashboard.py")

BAD_MARKERS = [
    "_ribbedebie_original_markdown",
    "_ribbedebie_markdown",
    "html-markdown-dedent-fix-v1",
]

def is_true_constant(node):
    return isinstance(node, ast.Constant) and node.value is True

def is_st_markdown_call(node):
    return (
        isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr == "markdown"
        and isinstance(node.func.value, ast.Name)
        and node.func.value.id == "st"
    )

def has_unsafe_allow_html_true(node):
    for kw in node.keywords:
        if kw.arg == "unsafe_allow_html" and is_true_constant(kw.value):
            return True
    return False

def find_function_ranges(tree):
    ranges = {}

    for node in ast.walk(tree):
        if isinstance(node, ast.FunctionDef):
            ranges[node.name] = (
                node.lineno,
                getattr(node, "end_lineno", node.lineno),
            )

    return ranges

def line_in_range(line, range_tuple):
    if not range_tuple:
        return False

    start, end = range_tuple
    return start <= line <= end

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--fail",
        action="store_true",
        help="Exit met foutcode als er overtredingen zijn.",
    )
    args = parser.parse_args()

    if not TARGET.exists():
        print(f"Niet gevonden: {TARGET}")
        return 2

    source = TARGET.read_text(encoding="utf-8-sig")
    lines = source.splitlines()

    marker_hits = []

    for marker in BAD_MARKERS:
        for idx, line in enumerate(lines, start=1):
            if marker in line:
                marker_hits.append((idx, marker))

    try:
        tree = ast.parse(source)
    except SyntaxError as exc:
        print("Python syntaxfout:")
        print(exc)
        return 2

    function_ranges = find_function_ranges(tree)
    render_safe_range = function_ranges.get("render_safe_html")

    violations = []

    for node in ast.walk(tree):
        if not is_st_markdown_call(node):
            continue

        if not has_unsafe_allow_html_true(node):
            continue

        line = node.lineno

        if line_in_range(line, render_safe_range):
            continue

        snippet = lines[line - 1].strip() if 0 <= line - 1 < len(lines) else ""
        violations.append((line, snippet))

    print("HTML-rendering policy check")
    print("===========================")
    print()
    print("Regel:")
    print("Direct st.markdown(..., unsafe_allow_html=True) mag niet buiten render_safe_html(...).")
    print()

    if marker_hits:
        print("Verboden globale wrapper/monkeypatch markers gevonden:")
        for line, marker in marker_hits:
            print(f"- regel {line}: {marker}")
        print()

    if violations:
        print("Directe unsafe st.markdown-calls gevonden:")
        for line, snippet in violations:
            print(f"- regel {line}: {snippet}")
        print()
        print("Oplossing per geval:")
        print("Vervang st.markdown(..., unsafe_allow_html=True) door render_safe_html(...).")
    else:
        print("Geen directe unsafe st.markdown-calls gevonden buiten render_safe_html.")

    if marker_hits or violations:
        if args.fail:
            return 1
        return 0

    return 0

if __name__ == "__main__":
    sys.exit(main())
