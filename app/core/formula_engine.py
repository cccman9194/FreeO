# -*- coding: utf-8 -*-
"""
formula_engine.py - 의존성 제로 AST 기반 안전한 MS Excel 호환 실시간 수식 계산 엔진
- 지원 함수: SUM, AVERAGE, AVG, COUNT, COUNTA, MIN, MAX, ROUND, ABS, IF, PRODUCT, MEDIAN, POWER, SQRT, SUMIF, COUNTIF, VLOOKUP, LEN, CONCAT
- 지원 연산: +, -, *, /, ^, %, 비교(=, <>, !=, <, <=, >, >=), 괄호, 셀/범위 참조(A1, $A$1, B2:D10)
- 순환 참조(#CYCLE!), 0 나누기(#DIV/0!), 값 오류(#VALUE!) 안전 처리 (eval 미사용)
"""

from __future__ import annotations

import ast
import math
import re
import statistics
from typing import Any, Callable, Dict, List, Optional, Set, Tuple


CELL_REF_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)")
RANGE_REF_RE = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)")


def col_letters_to_index(col_str: str) -> int:
    """'A' -> 0, 'B' -> 1, 'AA' -> 26 (0-based)"""
    idx = 0
    for ch in col_str.upper():
        idx = idx * 26 + (ord(ch) - ord('A') + 1)
    return idx - 1


def parse_cell_ref(ref: str) -> Optional[Tuple[int, int]]:
    m = CELL_REF_RE.fullmatch(ref.strip())
    if not m:
        return None
    col = col_letters_to_index(m.group(1))
    row = int(m.group(2)) - 1
    return row, col


def to_number(val: Any) -> Optional[float]:
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if val is None:
        return None
    s = str(val).strip().replace(",", "")
    if not s:
        return None
    if s.endswith("%"):
        try:
            return float(s[:-1]) / 100.0
        except ValueError:
            return None
    try:
        return float(s)
    except ValueError:
        return None


class ExcelFormulaEngine:
    """2D 그리드(0-based)에서 Excel 수식을 실시간 안전 계산하는 엔진."""

    def __init__(self, get_raw_value: Callable[[int, int], Any]):
        self._get_raw = get_raw_value
        self._cache: Dict[Tuple[int, int], Any] = {}
        self._visiting: Set[Tuple[int, int]] = set()

    def clear_cache(self):
        self._cache.clear()
        self._visiting.clear()

    def evaluate_cell(self, row: int, col: int) -> Any:
        key = (row, col)
        if key in self._cache:
            return self._cache[key]
        if key in self._visiting:
            return "#CYCLE!"

        raw = self._get_raw(row, col)
        if raw is None:
            return ""
        if isinstance(raw, (int, float)):
            self._cache[key] = raw
            return raw

        text = str(raw).strip()
        if not text.startswith("="):
            num = to_number(text)
            val = num if num is not None else text
            self._cache[key] = val
            return val

        self._visiting.add(key)
        try:
            result = self.evaluate_formula(text)
        finally:
            self._visiting.discard(key)
        self._cache[key] = result
        return result

    def _get_range_values(self, r1: int, c1: int, r2: int, c2: int) -> List[Any]:
        r_start, r_end = min(r1, r2), max(r1, r2)
        c_start, c_end = min(c1, c2), max(c1, c2)
        vals: List[Any] = []
        for r in range(r_start, r_end + 1):
            for c in range(c_start, c_end + 1):
                vals.append(self.evaluate_cell(r, c))
        return vals

    def _get_range_matrix(self, r1: int, c1: int, r2: int, c2: int) -> List[List[Any]]:
        r_start, r_end = min(r1, r2), max(r1, r2)
        c_start, c_end = min(c1, c2), max(c1, c2)
        mat: List[List[Any]] = []
        for r in range(r_start, r_end + 1):
            mat.append([self.evaluate_cell(r, c) for c in range(c_start, c_end + 1)])
        return mat

    @staticmethod
    def _flatten_numbers(args: List[Any]) -> List[float]:
        nums: List[float] = []
        for a in args:
            if isinstance(a, list):
                nums.extend(ExcelFormulaEngine._flatten_numbers(a))
            else:
                n = to_number(a)
                if n is not None:
                    nums.append(n)
        return nums

    def evaluate_formula(self, formula: str) -> Any:
        expr = formula.strip()
        if expr.startswith("="):
            expr = expr[1:].strip()
        if not expr:
            return ""

        try:
            return self._eval_expr(expr)
        except ZeroDivisionError:
            return "#DIV/0!"
        except ValueError as ve:
            msg = str(ve)
            if msg.startswith("#"):
                return msg
            return "#VALUE!"
        except Exception:
            return "#ERROR!"

    def _split_top_level_args(self, arg_str: str) -> List[str]:
        args: List[str] = []
        buf: List[str] = []
        depth = 0
        in_quote = False
        for ch in arg_str:
            if ch == '"':
                in_quote = not in_quote
                buf.append(ch)
            elif not in_quote:
                if ch == '(':
                    depth += 1
                    buf.append(ch)
                elif ch == ')':
                    depth -= 1
                    buf.append(ch)
                elif ch == ',' and depth == 0:
                    args.append("".join(buf).strip())
                    buf = []
                else:
                    buf.append(ch)
            else:
                buf.append(ch)
        if buf or arg_str.strip():
            args.append("".join(buf).strip())
        return args

    def _eval_expr(self, expr: str) -> Any:
        # 1. 가장 안쪽 함수 호출부터 재귀 치환 (토큰 저장소 활용)
        tokens: Dict[str, Any] = {}
        tok_idx = 0

        def make_tok(val: Any) -> str:
            nonlocal tok_idx
            tok_name = f"__TOK_{tok_idx}__"
            tok_idx += 1
            tokens[tok_name] = val
            return tok_name

        # 문자열 리터럴 보호
        def _repl_str(m: re.Match) -> str:
            return make_tok(m.group(1))
        work = re.sub(r'"([^"]*)"', _repl_str, expr)

        # 함수 호출 반복 평가 (내부 괄호에 다른 괄호가 없는 함수부터)
        func_re = re.compile(r"([A-Za-z_][A-Za-z0-9_]*)\(([^()]*)\)")
        for _ in range(64):
            m = func_re.search(work)
            if not m:
                break
            fname = m.group(1).upper()
            raw_args = m.group(2)
            arg_strs = self._split_top_level_args(raw_args) if raw_args.strip() else []
            val = self._call_function(fname, arg_strs, tokens)
            tok = make_tok(val)
            work = work[:m.start()] + tok + work[m.end():]

        # 남은 범위 참조가 단독으로 있을 경우 처리 불가하므로 셀 참조만 치환
        def _repl_cell(m: re.Match) -> str:
            full = m.group(0)
            if full.startswith("__TOK_"):
                return full
            rc = parse_cell_ref(full)
            if rc is None:
                return full
            val = self.evaluate_cell(rc[0], rc[1])
            if isinstance(val, str) and val.startswith("#"):
                raise ValueError(val)
            return make_tok(val if val != "" else 0.0)

        # __TOK_n__을 건드리지 않으면서 셀 참조 치환
        work = re.sub(r"(?<![A-Za-z0-9_])\$?[A-Za-z]{1,3}\$?\d+(?![A-Za-z0-9_])", _repl_cell, work)

        # 비교/논리 연산자 정규화 (^ -> **, <> -> !=, 단일 = -> ==)
        work = work.replace("^", "**").replace("<>", "!=")
        work = re.sub(r"(?<![<>!=])=(?!=)", "==", work)

        # AST 안전 평가
        tree = ast.parse(work, mode="eval")
        res = self._eval_ast_node(tree.body, tokens)
        if isinstance(res, float) and res.is_integer():
            return int(res)
        return res

    def _eval_arg(self, arg: str, tokens: Dict[str, Any], as_matrix: bool = False) -> Any:
        s = arg.strip()
        if not s:
            return 0.0
        # 범위 참조 확인 (예: A1:C5)
        rm = RANGE_REF_RE.fullmatch(s)
        if rm:
            r1, c1 = int(rm.group(2)) - 1, col_letters_to_index(rm.group(1))
            r2, c2 = int(rm.group(4)) - 1, col_letters_to_index(rm.group(3))
            if as_matrix:
                return self._get_range_matrix(r1, c1, r2, c2)
            return self._get_range_values(r1, c1, r2, c2)
        if s in tokens:
            return tokens[s]
        # 중첩 수식 평가 (현재 토큰 유지)
        sub_expr = s
        for tk, tv in tokens.items():
            if tk in sub_expr:
                if isinstance(tv, str):
                    sub_expr = sub_expr.replace(tk, f'"{tv}"')
                elif isinstance(tv, (int, float, bool)):
                    sub_expr = sub_expr.replace(tk, str(tv))
        return self._eval_expr(sub_expr)

    def _call_function(self, fname: str, arg_strs: List[str], tokens: Dict[str, Any]) -> Any:
        if fname == "IF":
            if len(arg_strs) < 2:
                return "#VALUE!"
            cond = self._eval_arg(arg_strs[0], tokens)
            if bool(cond):
                return self._eval_arg(arg_strs[1], tokens)
            return self._eval_arg(arg_strs[2], tokens) if len(arg_strs) >= 3 else False

        if fname == "VLOOKUP":
            if len(arg_strs) < 3:
                return "#VALUE!"
            lookup_val = self._eval_arg(arg_strs[0], tokens)
            mat = self._eval_arg(arg_strs[1], tokens, as_matrix=True)
            col_idx = int(to_number(self._eval_arg(arg_strs[2], tokens)) or 1) - 1
            if not isinstance(mat, list) or col_idx < 0:
                return "#REF!"
            for row in mat:
                if row and str(row[0]).strip() == str(lookup_val).strip():
                    return row[col_idx] if col_idx < len(row) else "#REF!"
            return "#N/A"

        if fname in ("SUMIF", "COUNTIF"):
            if len(arg_strs) < 2:
                return "#VALUE!"
            rng = self._eval_arg(arg_strs[0], tokens)
            if not isinstance(rng, list):
                rng = [rng]
            crit = str(self._eval_arg(arg_strs[1], tokens)).strip()
            sum_rng = self._eval_arg(arg_strs[2], tokens) if len(arg_strs) >= 3 else rng
            if not isinstance(sum_rng, list):
                sum_rng = [sum_rng]
            matched_vals: List[float] = []
            matched_cnt = 0
            for idx, v in enumerate(rng):
                if self._match_criteria(v, crit):
                    matched_cnt += 1
                    if idx < len(sum_rng):
                        n = to_number(sum_rng[idx])
                        if n is not None:
                            matched_vals.append(n)
            return matched_cnt if fname == "COUNTIF" else sum(matched_vals)

        evaled = [self._eval_arg(a, tokens) for a in arg_strs]

        if fname == "SUM":
            return sum(self._flatten_numbers(evaled))
        if fname in ("AVERAGE", "AVG"):
            nums = self._flatten_numbers(evaled)
            if not nums:
                return "#DIV/0!"
            return sum(nums) / len(nums)
        if fname == "COUNT":
            return len(self._flatten_numbers(evaled))
        if fname == "COUNTA":
            flat = []
            for a in evaled:
                if isinstance(a, list):
                    flat.extend(a)
                else:
                    flat.append(a)
            return sum(1 for x in flat if x is not None and str(x).strip() != "")
        if fname == "MIN":
            nums = self._flatten_numbers(evaled)
            return min(nums) if nums else 0
        if fname == "MAX":
            nums = self._flatten_numbers(evaled)
            return max(nums) if nums else 0
        if fname == "MEDIAN":
            nums = self._flatten_numbers(evaled)
            return statistics.median(nums) if nums else 0
        if fname == "PRODUCT":
            nums = self._flatten_numbers(evaled)
            res = 1.0
            for n in nums:
                res *= n
            return res if nums else 0
        if fname == "ABS":
            n = to_number(evaled[0]) if evaled else 0.0
            return abs(n or 0.0)
        if fname == "ROUND":
            n = to_number(evaled[0]) if evaled else 0.0
            d = int(to_number(evaled[1]) or 0) if len(evaled) >= 2 else 0
            return round(n or 0.0, d)
        if fname == "SQRT":
            n = to_number(evaled[0]) if evaled else 0.0
            if n is None or n < 0:
                return "#NUM!"
            return math.sqrt(n)
        if fname == "POWER":
            a = to_number(evaled[0]) if evaled else 0.0
            b = to_number(evaled[1]) if len(evaled) >= 2 else 1.0
            return math.pow(a or 0.0, b or 1.0)
        if fname == "LEN":
            return len(str(evaled[0])) if evaled else 0
        if fname in ("CONCAT", "CONCATENATE"):
            out = []
            for a in evaled:
                if isinstance(a, list):
                    out.extend(str(x) for x in a if x is not None)
                else:
                    out.append(str(a))
            return "".join(out)
        if fname == "UPPER":
            return str(evaled[0]).upper() if evaled else ""
        if fname == "LOWER":
            return str(evaled[0]).lower() if evaled else ""

        raise ValueError("#NAME?")

    @staticmethod
    def _match_criteria(val: Any, crit: str) -> bool:
        m = re.match(r"^(>=|<=|<>|!=|>|<|=)\s*(.+)$", crit)
        if m:
            op, rhs = m.group(1), m.group(2).strip()
            ln, rn = to_number(val), to_number(rhs)
            if ln is not None and rn is not None:
                if op == ">=": return ln >= rn
                if op == "<=": return ln <= rn
                if op in ("<>", "!="): return ln != rn
                if op == ">": return ln > rn
                if op == "<": return ln < rn
                if op == "=": return ln == rn
            ls = str(val).strip()
            if op in ("<>", "!="): return ls != rhs
            if op == "=": return ls == rhs
            return False
        ln, rn = to_number(val), to_number(crit)
        if ln is not None and rn is not None:
            return ln == rn
        return str(val).strip().lower() == crit.lower()

    def _eval_ast_node(self, node: ast.AST, tokens: Dict[str, Any]) -> Any:
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.Name):
            if node.id in tokens:
                return tokens[node.id]
            if node.id.upper() == "TRUE":
                return True
            if node.id.upper() == "FALSE":
                return False
            raise ValueError("#NAME?")
        if isinstance(node, ast.UnaryOp):
            operand = self._eval_ast_node(node.operand, tokens)
            n = to_number(operand)
            if n is None:
                raise ValueError("#VALUE!")
            if isinstance(node.op, ast.UAdd):
                return +n
            if isinstance(node.op, ast.USub):
                return -n
            raise ValueError("#VALUE!")
        if isinstance(node, ast.BinOp):
            left = self._eval_ast_node(node.left, tokens)
            right = self._eval_ast_node(node.right, tokens)
            if isinstance(node.op, ast.Add) and (isinstance(left, str) or isinstance(right, str)):
                ln, rn = to_number(left), to_number(right)
                if ln is None or rn is None:
                    return f"{left}{right}"
            ln, rn = to_number(left), to_number(right)
            if ln is None or rn is None:
                raise ValueError("#VALUE!")
            if isinstance(node.op, ast.Add): return ln + rn
            if isinstance(node.op, ast.Sub): return ln - rn
            if isinstance(node.op, ast.Mult): return ln * rn
            if isinstance(node.op, ast.Div):
                if rn == 0:
                    raise ZeroDivisionError()
                return ln / rn
            if isinstance(node.op, ast.Pow): return ln ** rn
            if isinstance(node.op, ast.Mod):
                if rn == 0:
                    raise ZeroDivisionError()
                return ln % rn
            raise ValueError("#VALUE!")
        if isinstance(node, ast.Compare):
            left = self._eval_ast_node(node.left, tokens)
            for op, comp in zip(node.ops, node.comparators):
                right = self._eval_ast_node(comp, tokens)
                ln, rn = to_number(left), to_number(right)
                a, b = (ln, rn) if (ln is not None and rn is not None) else (str(left), str(right))
                if isinstance(op, ast.Eq): ok = (a == b)
                elif isinstance(op, ast.NotEq): ok = (a != b)
                elif isinstance(op, ast.Lt): ok = (a < b)
                elif isinstance(op, ast.LtE): ok = (a <= b)
                elif isinstance(op, ast.Gt): ok = (a > b)
                elif isinstance(op, ast.GtE): ok = (a >= b)
                else: ok = False
                if not ok:
                    return False
                left = right
            return True
        raise ValueError("#ERROR!")


def format_eval_result(val: Any) -> str:
    """수식 계산 결과를 보기 좋은 문자열로 포맷합니다."""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, int):
        return f"{val:,}"
    if isinstance(val, float):
        if val.is_integer():
            return f"{int(val):,}"
        return f"{val:,.4f}".rstrip("0").rstrip(".")
    return str(val)
