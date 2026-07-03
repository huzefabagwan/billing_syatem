"""simple_calculator.py

A small, well-tested command-line calculator.

Features:
- add, sub, mul, div
- pow (power), sqrt, percent
- interactive mode when run without arguments
- --demo to run a quick self-check

Usage (PowerShell):
  python .\simple_calculator.py --demo
  python .\simple_calculator.py  add 2 3
  python .\simple_calculator.py  div 10 0

"""
from __future__ import annotations
import sys
import math
import argparse
from typing import Tuple

__version__ = "0.1.0"


def add(a: float, b: float) -> float:
    return a + b


def sub(a: float, b: float) -> float:
    return a - b


def mul(a: float, b: float) -> float:
    return a * b


def div(a: float, b: float) -> float:
    if b == 0:
        raise ZeroDivisionError("division by zero")
    return a / b


def power(a: float, b: float) -> float:
    return a ** b


def sqrt(a: float) -> float:
    if a < 0:
        raise ValueError("math domain error: sqrt of negative number")
    return math.sqrt(a)


def percent(a: float, b: float) -> float:
    """Compute (a percent of b) -> (a/100)*b
    Example: percent(20, 50) -> 10.0 (20% of 50)
    """
    return (a / 100.0) * b


OP_MAP = {
    "add": (add, 2),
    "sub": (sub, 2),
    "mul": (mul, 2),
    "div": (div, 2),
    "pow": (power, 2),
    "sqrt": (sqrt, 1),
    "percent": (percent, 2),
}


def parse_args(argv: list[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(prog="simple_calculator.py", description="Tiny calculator CLI")
    p.add_argument("op", nargs="?", choices=OP_MAP.keys(), help="operation")
    p.add_argument("nums", nargs="*", help="numbers for operation")
    p.add_argument("--demo", action="store_true", help="run a quick demo/tests")
    p.add_argument("--version", action="store_true", help="show version and exit")
    return p.parse_args(argv)


def run_operation(op_name: str, nums: list[str]) -> Tuple[str, float]:
    func, arity = OP_MAP[op_name]
    if len(nums) != arity:
        raise ValueError(f"operation '{op_name}' requires {arity} argument(s), got {len(nums)}")
    try:
        parsed = [float(x) for x in nums]
    except ValueError as e:
        raise ValueError("invalid number") from e
    result = func(*parsed)
    return (f"{op_name}({', '.join(nums)})", result)


def interactive_mode() -> None:
    print("Simple Calculator (type 'help' for commands, 'quit' to exit)")
    print("operations: " + ", ".join(OP_MAP.keys()))
    while True:
        try:
            line = input("calc> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break
        if not line:
            continue
        if line.lower() in ("quit", "exit"):
            break
        if line.lower() == "help":
            print("Usage: <op> <num1> <num2?> (op can be add sub mul div pow sqrt percent)")
            continue
        parts = line.split()
        op = parts[0]
        nums = parts[1:]
        if op not in OP_MAP:
            print(f"unknown op '{op}'. type 'help' to see available operations")
            continue
        try:
            name, res = run_operation(op, nums)
        except Exception as e:
            print("error:", e)
        else:
            print(res)


def demo() -> None:
    tests = [
        ("add", ["2", "3"], 5.0),
        ("sub", ["5", "1"], 4.0),
        ("mul", ["3", "4"], 12.0),
        ("div", ["10", "2"], 5.0),
        ("pow", ["2", "3"], 8.0),
        ("sqrt", ["16"], 4.0),
        ("percent", ["20", "50"], 10.0),
    ]
    ok = 0
    for op, nums, expected in tests:
        try:
            name, res = run_operation(op, nums)
        except Exception as e:
            print(f"{op} -> ERROR: {e}")
        else:
            passed = math.isclose(res, expected, rel_tol=1e-9)
            print(f"{name} = {res} (expected {expected}) -> {'OK' if passed else 'FAIL'}")
            ok += 1 if passed else 0
    print(f"{ok}/{len(tests)} tests passed")


def main(argv: list[str] | None = None) -> int:
    argv = argv if argv is not None else sys.argv[1:]
    args = parse_args(argv)
    if args.version:
        print(__version__)
        return 0
    if args.demo:
        demo()
        return 0
    if not args.op:
        interactive_mode()
        return 0
    try:
        name, res = run_operation(args.op, args.nums)
    except Exception as e:
        print("error:", e)
        return 2
    print(res)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
