"""The functions a formula can call, and how each takes its arguments.

Excel hands an argument over in one of a few ways, and which one a
parameter uses decides what a range given to it does:

- ``VALUE``: one scalar. A range is cut down to the cell in the formula's
  own row or column, the implicit intersection, unless the formula is an
  array formula; an array makes the call run once per item and give an
  array back, which is how ``ABS({-1,-2})`` is ``{1,2}``.
- ``RANGE``: the reference, array or scalar as it is, for a function that
  reads many values, such as SUM, or needs the shape, such as INDEX.
- ``REFERENCE``: a reference and nothing else, for ROW, OFFSET, COUNTIF's
  ranges and the like. Anything else is ``#VALUE!``, and an array is one
  ``#VALUE!`` an item: the call runs once per item as it does for a single
  value, and no item is a reference. That is how ``COUNTIF(x,1)`` inside a
  LAMBDA given an array comes to be an array, which GROUPBY then refuses.
- ``LAZY``: the argument's tree, not yet evaluated, for IF and the others
  that evaluate only what they need.

An implementation takes the evaluation context first, then its arguments;
an argument not given is left to the implementation's own default, and one
given empty, as in ``IF(A1,,2)``, is :data:`~.values.EMPTY`. It raises
:class:`~.values.ExcelError` to return an error.

A legacy formula -- one Range.Formula writes, or a file keeps without
``t="array"`` -- is worked out as Excel worked formulas out before
dynamic arrays, and a function declares where that differs, as
pyOpenVBA measured through Range.Formula (tests/fixtures/formula/):
``legacy_first`` are the places that take only the first item of an array
given there, even inside SUMPRODUCT, ``SUM(INDEX({1,2;3,4},{1,2},{1,2}))``
being 1; ``legacy_cell`` the places worked out as a cell works a value
out rather than whole, ``SUM(TRANSPOSE(A1:A3*2))`` being #VALUE! in row 5;
``legacy_corner`` the places that take the first cell of a range, not
the one in the formula's row; and ``legacy_as_cell`` a function that
works all its arguments out as a cell does, even inside an argument
worked out whole, as IF does inside SUMPRODUCT.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
from enum import Enum
from decimal import DecimalException
from typing import TYPE_CHECKING, Any

from pyopenvba.formula._calc.nodes import Call, CellReference, Missing, NameReference, Node, Paren
from pyopenvba.formula._calc.cells import CellError
from pyopenvba.formula._calc.values import EMPTY, NUM, REF as REF_ERROR, VALUE, Array, ExcelError, Reference, Scalar, Value

if TYPE_CHECKING:
    from pyopenvba.formula._calc.evaluator import Context


class Kind(Enum):
    VALUE = "value"
    RANGE = "range"
    ARRAY = "array"
    REFERENCE = "reference"
    LAZY = "lazy"


V = Kind.VALUE
R = Kind.RANGE
A = Kind.ARRAY
REF = Kind.REFERENCE
LAZY = Kind.LAZY

#: The most arguments Excel lets a call have.
MAX_ARGUMENTS = 255

#: The functions that read every sheet of a 3D reference, Jan:Mar!A1, given for a range, and those that give #REF!
#: for one: the ones that take it as an array, which it cannot be, and the operators' ANCHORARRAY, Jan:Mar!A1#, and
#: SINGLE, @Jan:Mar!A1.
#: Every other function given one for a range gives #VALUE!, and one given for a single value is #REF!, as pyOpenVBA
#: measured every function that takes a range (tests/fixtures/three_d_functions.json).
THREE_D_READ = frozenset({
    "AND", "AVEDEV", "AVERAGE", "AVERAGEA", "CONCAT", "COUNT", "COUNTA", "DEVSQ", "FREQUENCY", "GEOMEAN", "HARMEAN",
    "HSTACK", "KURT", "LARGE", "MAX", "MAXA", "MEDIAN", "MIN", "MINA", "MIRR", "NPV", "OR", "PERCENTILE",
    "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK", "PERCENTRANK.EXC", "PERCENTRANK.INC", "PRODUCT", "QUARTILE",
    "QUARTILE.EXC", "QUARTILE.INC", "RANK", "RANK.AVG", "RANK.EQ", "SHEET", "SHEETS", "SKEW", "SKEW.P", "SMALL",
    "STDEV", "STDEV.P", "STDEV.S", "STDEVA", "STDEVP", "STDEVPA", "SUM", "SUMSQ", "TEXTJOIN", "TOCOL", "TOROW",
    "TRIMMEAN", "VAR", "VAR.P", "VAR.S", "VARA", "VARP", "VARPA", "VSTACK", "XOR", "Z.TEST", "ZTEST",
})
THREE_D_ARRAY = frozenset({
    "ANCHORARRAY", "ARRAYTOTEXT", "CHISQ.TEST", "CHITEST", "CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S",
    "EXPAND", "F.TEST", "FORECAST", "FORECAST.LINEAR", "FTEST", "INTERCEPT", "MDETERM", "MINVERSE", "MMULT", "MODE",
    "MODE.MULT", "MODE.SNGL", "PEARSON", "PROB", "RSQ", "SINGLE", "SLOPE", "SORT", "SORTBY", "STEYX", "SUMPRODUCT",
    "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "T.TEST", "TEXTAFTER", "TEXTBEFORE", "TEXTSPLIT", "TRANSPOSE", "TTEST",
    "UNIQUE", "WRAPCOLS", "WRAPROWS",
})
#: Functions whose single value is a range's cell, N and T: a 3D reference given there is #VALUE! too.
THREE_D_REFUSED_VALUES = frozenset({"N", "T"})

#: The functions whose last argument, what they give for an error, Excel works out only when the first holds one:
#: IFERROR(1,A5) in A5 reads no A5 and closes no loop (pyOpenVBA's tests/fixtures/self_reference.json).
_FALLBACKS: dict[str, Callable[[object], bool]] = {
    "IFERROR": lambda value: isinstance(value, CellError),
    "IFNA": lambda value: isinstance(value, CellError) and value.code == "#N/A",
}

Implementation = Callable[..., Any]


@dataclass(frozen=True)
class Function:
    name: str
    implementation: Implementation
    kinds: tuple[Kind, ...]
    minimum: int
    maximum: int
    #: How many of the last kinds repeat for arguments past the declared
    #: ones: 1 for SUM's numbers, 2 for SUMIFS's range and criterion pairs.
    repeat: int = 1
    #: Whether a result can change with nothing in the workbook changing,
    #: as NOW's does.
    volatile: bool = False
    #: What a legacy formula does differently, as the module docstring has it.
    legacy_first: frozenset[int] = frozenset()
    legacy_cell: frozenset[int] = frozenset()
    legacy_corner: frozenset[int] = frozenset()
    legacy_as_cell: bool = False
    #: Scalar positions that reject a reference with #REF! instead of reading
    #: its cells. Native GETPIVOTDATA treats its data-field argument this way.
    reject_references: frozenset[int] = frozenset()
    #: Reference-capable functions hand their result on without value coercion.
    reference_result: bool = False
    #: Scalar positions where a range of several cells worked out as an array is #VALUE!, where an array is still worked
    #: out item by item: the database functions' field, from a macro and inside ARRAYTOTEXT (pyOpenVBA's
    #: tests/fixtures/worksheet_function_rivals.json). A range a cell's own formula gives, not measured, is as before.
    one_cell: frozenset[int] = frozenset()
    #: Scalar positions where a range of several cells is cut to the formula's row or column, in any formula, where an
    #: array is still worked out item by item: LINEST's and LOGEST's switches, TREND's and GROWTH's constant
    #: (pyOpenVBA's tests/fixtures/worksheet_function_rivals.json).
    intersected: frozenset[int] = frozenset()

    def kind(self, index: int) -> Kind:
        if index < len(self.kinds):
            return self.kinds[index]
        tail = self.kinds[-self.repeat :]
        return tail[(index - len(self.kinds)) % self.repeat]


FUNCTIONS: dict[str, Function] = {}


def function(
    name: str,
    *kinds: Kind,
    minimum: int | None = None,
    maximum: int | None = None,
    repeat: int = 1,
    volatile: bool = False,
    legacy_first: tuple[int, ...] = (),
    legacy_cell: tuple[int, ...] = (),
    legacy_corner: tuple[int, ...] = (),
    legacy_as_cell: bool = False,
    reject_references: tuple[int, ...] = (),
    reference_result: bool = False,
    one_cell: tuple[int, ...] = (),
    intersected: tuple[int, ...] = (),
) -> Callable[[Implementation], Implementation]:
    """Register an implementation under ``name``. With no ``minimum`` every
    declared argument is required; with no ``maximum`` no more are allowed.
    """

    def register(implementation: Implementation) -> Implementation:
        FUNCTIONS[name] = Function(
            name,
            implementation,
            kinds,
            len(kinds) if minimum is None else minimum,
            len(kinds) if maximum is None else maximum,
            repeat,
            volatile,
            frozenset(legacy_first),
            frozenset(legacy_cell),
            frozenset(legacy_corner),
            legacy_as_cell,
            frozenset(reject_references),
            reference_result,
            frozenset(one_cell),
            frozenset(intersected),
        )
        return implementation

    return register


def call(entry: Function, context: Context, nodes: tuple[Node, ...]) -> Value:
    """Evaluate the arguments the way each parameter takes them, and call."""
    if context.legacy and context.array and entry.legacy_as_cell:
        # Inside an argument worked out whole, a legacy formula's IF works its own arguments out as a cell does.
        context.array = False
        try:
            return call(entry, context, nodes)
        finally:
            context.array = True
    args: list[Any] = []
    lifted: list[int] = []
    early_error: CellError | None = None
    for index, node in enumerate(nodes):
        kind = entry.kind(index)
        if kind is Kind.LAZY:
            args.append(node)
            continue
        if isinstance(node, Missing):
            args.append(EMPTY)
            continue
        if index == 1 and entry.name in _FALLBACKS and not isinstance(args[0], Array) \
                and not _FALLBACKS[entry.name](args[0]) and (context.legacy or isinstance(node, CellReference)):
            # Not needed, the fallback is not worked out; it could only have stretched the answer into an array
            # where it is a range or an array itself in a dynamic formula, which is worked out as before.
            args.append(EMPTY)
            continue
        as_cell = context.legacy and index in entry.legacy_cell
        whole = kind is Kind.ARRAY and not as_cell
        if as_cell:
            # A legacy_cell place is worked out as a cell works a value out, a range cut to the formula's row or
            # column, even inside an argument worked out whole: INDEX(TRANSPOSE(A1:A3),1,2) in row 6 is #VALUE!
            # (pyOfficeEditor's measurement).
            saved = context.array
            context.array = False
            try:
                value = context.evaluate(node)
                if isinstance(value, Reference):
                    value = context.implicit(value)
            finally:
                context.array = saved
        else:
            value = context.evaluate_array(node) if whole else context.evaluate(node)
        if isinstance(value, Reference) and value.three_d and entry.name not in THREE_D_READ \
                and (kind is not Kind.VALUE or entry.name in THREE_D_REFUSED_VALUES):
            return REF_ERROR if entry.name in THREE_D_ARRAY else VALUE
        if index in entry.reject_references and isinstance(value, Reference):
            return REF_ERROR
        if index in entry.reject_references and isinstance(value, Array) and not context.array:
            expression = node
            while isinstance(expression, Paren):
                expression = expression.inner
            source = FUNCTIONS.get(expression.function) if isinstance(expression, Call) else None
            if isinstance(expression, NameReference) or (source is not None and source.reference_result):
                return VALUE
        if kind is Kind.VALUE:
            if index in entry.one_cell and context.array and isinstance(value, Reference) \
                    and not (value.area is not None and value.area.is_cell):
                return VALUE
            if index in entry.intersected and isinstance(value, Reference):
                value = context.implicit(value)
            if context.legacy and index in entry.legacy_corner and isinstance(value, Reference) \
                    and value.area is not None and not context.array:
                value = context.book.cell(value.area.sheet, value.area.top, value.area.left)
            value = context.operand(value)
            if isinstance(value, Array):
                if context.legacy and index in entry.legacy_first:
                    value = context.first(value)
                else:
                    lifted.append(index)
        elif kind is Kind.REFERENCE and not isinstance(value, Reference):
            if isinstance(value, CellError):
                # An error where only a range will do is handed on, ROW(#REF!) and LET(x,NA(),COUNTIF(x,1)) being
                # the error (pyOpenVBA's tests/fixtures/formula/reference_errors.json).
                if early_error is None:
                    early_error = value
            elif not isinstance(value, Array):
                if early_error is None:
                    early_error = VALUE
            else:
                lifted.append(index)
        args.append(value)
    if early_error is not None:
        if lifted and context.from_macro:
            arrays: list[Array] = [args[index] for index in lifted]
            height = max(array.height for array in arrays)
            width = max(array.width for array in arrays)
            return Array([[early_error] * width for _ in range(height)])
        return early_error
    if lifted:
        return _lift(entry, context, args, lifted)
    return invoke(entry, context, args)


def invoke(entry: Function, context: Context, args: list[Any]) -> Value:
    try:
        result: Value = entry.implementation(context, *args)
    except ExcelError as error:
        return error.error
    except (OverflowError, DecimalException):
        # A number past what the arithmetic holds, as Excel's own overflow is (tests/fixtures/worksheet_function_kinds.json).
        return NUM
    return result


class LiftedRangeError(Exception):
    """A macro's call, lifted over an array, whose item answers a range of several cells."""


def _lift(entry: Function, context: Context, args: list[Any], positions: list[int]) -> Array:
    """Call once per item of the arrays given for single values or for
    references, an item never being a reference."""
    arrays: list[Array] = [args[index] for index in positions]
    height = max(array.height for array in arrays)
    width = max(array.width for array in arrays)
    if any(entry.kind(index) is Kind.REFERENCE for index in positions):
        return Array([[VALUE] * width for _ in range(height)])
    rows: list[list[Scalar]] = []
    for row in range(height):
        items: list[Scalar] = []
        for column in range(width):
            each = list(args)
            for index in positions:
                each[index] = args[index].at(row, column)
            answer = invoke(entry, context, each)
            if context.from_macro and isinstance(answer, Reference) and answer.area is not None and not answer.area.is_cell:
                # Called from a macro, an item that finds several cells answers their first cell, or #VALUE! once a
                # formula was calculated earlier in the macro: not modelled (tests/fixtures/xlookup_rounds.json).
                raise LiftedRangeError(entry.name)
            items.append(context.first(answer))
        rows.append(items)
    return Array(rows)


__all__ = ["FUNCTIONS", "LAZY", "MAX_ARGUMENTS", "REF", "A", "Function", "Kind", "LiftedRangeError", "R", "V", "call", "function",
           "invoke"]
