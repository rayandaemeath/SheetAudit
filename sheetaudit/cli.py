"""CLI: exit 0 clean, 1 findings, 2 invalid input."""
import argparse
import json
import sys
from pathlib import Path

from .audit import audit, InputError


def main(argv=None):
    parser = argparse.ArgumentParser(description="Audit Excel/CSV table quality locally without modifying inputs.")
    parser.add_argument("input", type=Path)
    parser.add_argument("--rules", required=True, type=Path)
    parser.add_argument("--sheet")
    args = parser.parse_args(argv)
    try:
        rules = json.loads(args.rules.read_text(encoding="utf-8-sig"))
        result = audit(args.input, rules, args.sheet)
    except (OSError, ValueError, TypeError, KeyError) as exc:
        print(f"Input error: {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Unable to read workbook ({type(exc).__name__})", file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=True, indent=2))
    return 1 if result["issue_count"] else 0
