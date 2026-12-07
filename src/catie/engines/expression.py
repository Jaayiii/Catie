"""Bounded arithmetic over named Decimal facts; never executes user code."""

import ast
from decimal import Decimal, DivisionByZero, InvalidOperation
from typing import Mapping


class MissingFact(ValueError):
    """A referenced fact is unavailable, including an empty amount."""


def dependencies(expression: str) -> set[str]:
    tree = _parse(expression)
    return {node.id for node in ast.walk(tree) if isinstance(node, ast.Name)}


def _parse(expression: str) -> ast.Expression:
    if not expression or len(expression) > 256:
        raise ValueError("表达式为空或过长")
    try:
        tree = ast.parse(expression, mode="eval")
    except SyntaxError as error:
        raise ValueError("表达式语法错误") from error
    nodes = list(ast.walk(tree))
    if len(nodes) > 64:
        raise ValueError("表达式节点过多")
    allowed = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Name, ast.Load,
               ast.Constant, ast.Add, ast.Sub, ast.Mult, ast.Div, ast.UAdd, ast.USub)
    if any(not isinstance(node, allowed) for node in nodes):
        raise ValueError("表达式含不允许的运算")
    for node in nodes:
        if isinstance(node, ast.Constant) and (isinstance(node.value, bool) or not isinstance(node.value, (int, float))):
            raise ValueError("表达式常量须为数字")
        if isinstance(node, ast.Constant) and len(str(node.value)) > 30:
            raise ValueError("数字常量精度过高")
    return tree


def evaluate(expression: str, facts: Mapping[str, Decimal | None]) -> Decimal:
    """Evaluate only +, -, *, / and signs, with exact decimal constants."""
    tree = _parse(expression)

    def visit(node: ast.AST, depth: int = 0) -> Decimal:
        if depth > 20:
            raise ValueError("表达式嵌套过深")
        if isinstance(node, ast.Name):
            value = facts.get(node.id)
            if value is None:
                raise MissingFact(f"缺少金额: {node.id}")
            return value
        if isinstance(node, ast.Constant):
            return Decimal(str(node.value))
        if isinstance(node, ast.UnaryOp):
            value = visit(node.operand, depth + 1)
            return -value if isinstance(node.op, ast.USub) else value
        if isinstance(node, ast.BinOp):
            left, right = visit(node.left, depth + 1), visit(node.right, depth + 1)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if not right:
                raise ZeroDivisionError("表达式除零")
            return left / right
        raise ValueError("表达式节点不受支持")

    try:
        result = visit(tree.body)
    except (DivisionByZero, InvalidOperation) as error:
        raise ValueError("表达式计算错误") from error
    if not result.is_finite() or len(result.as_tuple().digits) > 40:
        raise ValueError("表达式结果超出精度限制")
    return result
