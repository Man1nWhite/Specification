"""A headless mock of the Word COM surface that ``СформироватьТКП`` automates.

pyOpenVBA interprets the Excel side of the macro but cannot start a real Word
COM server, so the Word-side code used to be verified by parse only. This module
supplies the small, bounded Word object model the macro actually touches
(``Documents.Add``, ``Bookmarks``, ``Tables.Add``, ``Cell``/``Rows``/``Columns``,
``Borders``/``Shading``/``Font``/``ParagraphFormat``) as recording VBA objects, and
patches the few real-world members the interpreter leaves unimplemented
(``Dir$``, ``GetObject``, ``Application.PathSeparator``). The result lets the test
suite *run* ``СформироватьТКП`` end to end and assert on what it built and how it
cleaned up on failure — not merely that it parses.

The mock is deliberately faithful only to the members the macro uses; an
unexpected member raises so a future macro edit cannot silently pass against an
incomplete model.
"""

from __future__ import annotations

import os
from pathlib import Path

from pyopenvba.interpreter._objects import MemberSpec, VBAObject
from pyopenvba.interpreter._runtime import UNRESOLVED
from pyopenvba.interpreter._values import NOTHING, to_text


class _Mock(VBAObject):
    """Base: a property bag plus child objects, dispatched like a VBA object."""

    vba_type_name = "Object"

    def __init__(self) -> None:
        self._props: dict[str, object] = {}
        self._children: dict[str, object] = {}

    def vba_get(self, name, args=(), named=None):
        key = name.lower()
        if key in self._children:
            child = self._children[key]
            # A collection reached as ``Bookmarks("Num")`` arrives here with the
            # index as an argument; apply the child's default member (Item).
            if (args or named) and isinstance(child, VBAObject):
                spec = child.vba_default_member()
                if spec is not None:
                    return child.vba_get(spec.name, args, named)
            return child
        if key in self._props:
            return self._props[key]
        return self._method(key, list(args), named or {})

    def vba_set(self, name, value, args=(), named=None, by_ref=False):
        self._props[name.lower()] = value

    def _method(self, key, args, named):
        raise AssertionError(f"{self.vba_type_name}.{key} is not part of the Word mock")

    def prop(self, name, default=None):
        return self._props.get(name.lower(), default)


def _item_spec() -> MemberSpec:
    return MemberSpec(name="Item", kind="property", default=True)


class _Font(_Mock):
    vba_type_name = "Font"


class _ParagraphFormat(_Mock):
    vba_type_name = "ParagraphFormat"


class _Shading(_Mock):
    vba_type_name = "Shading"


class _Borders(_Mock):
    vba_type_name = "Borders"


class _Cells(_Mock):
    vba_type_name = "Cells"


class _Range(_Mock):
    vba_type_name = "Range"

    def __init__(self, owner=None) -> None:
        super().__init__()
        self._owner = owner
        self._children["paragraphformat"] = _ParagraphFormat()
        self._children["font"] = _Font()
        self._children["cells"] = _Cells()
        self._children["tables"] = _Tables()
        self.deleted = False

    def vba_set(self, name, value, args=(), named=None, by_ref=False):
        super().vba_set(name, value, args, named, by_ref=by_ref)
        # Cell text is written as Cell(r, c).Range.Text; mirror it onto the
        # owning table so the whole grid can be compared with the Python engine.
        if name.lower() == "text" and isinstance(self._owner, _Cell):
            cell = self._owner
            cell._table.cells[(cell._row, cell._col)] = to_text(value)

    def _method(self, key, args, named):
        if key == "delete":
            self.deleted = True
            return NOTHING
        return super()._method(key, args, named)


class _Bookmark(_Mock):
    vba_type_name = "Bookmark"

    def __init__(self) -> None:
        super().__init__()
        self._children["range"] = _Range(self)


class _Bookmarks(_Mock):
    vba_type_name = "Bookmarks"

    def __init__(self, present: set[str]) -> None:
        super().__init__()
        self._present = {n.lower() for n in present}
        self._items: dict[str, _Bookmark] = {}

    def vba_default_member(self):
        return _item_spec()

    def _method(self, key, args, named):
        if key == "exists":
            return to_text(args[0]).lower() in self._present
        if key == "item":
            name = to_text(args[0])
            return self._items.setdefault(name.lower(), _Bookmark())
        return super()._method(key, args, named)

    def text(self, name: str) -> str:
        bookmark = self._items.get(name.lower())
        return "" if bookmark is None else to_text(bookmark._children["range"].prop("text", ""))


class _Cell(_Mock):
    vba_type_name = "Cell"

    def __init__(self, table: _Table, row: int, col: int) -> None:
        super().__init__()
        self._table = table
        self._row = row
        self._col = col
        self._children["range"] = _Range(self)


class _Row(_Mock):
    vba_type_name = "Row"

    def __init__(self) -> None:
        super().__init__()
        self._children["range"] = _Range(self)
        self._children["shading"] = _Shading()


class _Rows(_Mock):
    vba_type_name = "Rows"

    def __init__(self) -> None:
        super().__init__()
        self._items: dict[int, _Row] = {}

    def vba_default_member(self):
        return _item_spec()

    def _method(self, key, args, named):
        if key == "item":
            index = int(args[0])
            return self._items.setdefault(index, _Row())
        return super()._method(key, args, named)


class _Column(_Mock):
    vba_type_name = "Column"


class _Columns(_Mock):
    vba_type_name = "Columns"

    def __init__(self) -> None:
        super().__init__()
        self._items: dict[int, _Column] = {}

    def vba_default_member(self):
        return _item_spec()

    def _method(self, key, args, named):
        if key == "item":
            index = int(args[0])
            return self._items.setdefault(index, _Column())
        return super()._method(key, args, named)


class _Table(_Mock):
    vba_type_name = "Table"

    def __init__(self, rows: int, cols: int) -> None:
        super().__init__()
        self.row_count = rows
        self.col_count = cols
        self.cells: dict[tuple[int, int], str] = {}
        self._cells: dict[tuple[int, int], _Cell] = {}
        self._children["rows"] = _Rows()
        self._children["columns"] = _Columns()
        self._children["borders"] = _Borders()
        self._children["range"] = _Range(self)
        self.deleted = False

    def _method(self, key, args, named):
        if key == "cell":
            row, col = int(args[0]), int(args[1])
            return self._cells.setdefault((row, col), _Cell(self, row, col))
        if key == "delete":
            self.deleted = True
            return NOTHING
        return super()._method(key, args, named)

    def grid(self) -> list[list[str]]:
        return [
            [self.cells.get((r, c), "") for c in range(1, self.col_count + 1)] for r in range(1, self.row_count + 1)
        ]


class _Tables(_Mock):
    vba_type_name = "Tables"

    def __init__(self) -> None:
        super().__init__()
        self._items: list[_Table] = []
        self.add_calls = 0
        self.fail_on_add: Exception | None = None

    def vba_default_member(self):
        return _item_spec()

    def _method(self, key, args, named):
        if key == "add":
            self.add_calls += 1
            if self.fail_on_add is not None:
                raise self.fail_on_add
            table = _Table(int(args[1]), int(args[2]))
            self._items.append(table)
            return table
        if key == "item":
            return self._items[int(args[0]) - 1]
        return super()._method(key, args, named)

    @property
    def count(self) -> int:
        return len(self._items)

    def vba_get(self, name, args=(), named=None):
        if name.lower() == "count" and not args:
            return self.count
        return super().vba_get(name, args, named)


class _Document(_Mock):
    vba_type_name = "Document"

    def __init__(self, bookmarks: set[str]) -> None:
        super().__init__()
        self._children["bookmarks"] = _Bookmarks(bookmarks)
        self._children["tables"] = _Tables()
        self.closed: list[object] = []
        self.template: str = ""

    def _method(self, key, args, named):
        if key == "close":
            self.closed.append(args[0] if args else NOTHING)
            return NOTHING
        return super()._method(key, args, named)


class _Documents(_Mock):
    vba_type_name = "Documents"

    def __init__(self, bookmarks: set[str], fail_tables_add: Exception | None = None) -> None:
        super().__init__()
        self._bookmarks = bookmarks
        self._fail_tables_add = fail_tables_add
        self.added: list[_Document] = []
        self.fail_on_add: Exception | None = None

    def _method(self, key, args, named):
        if key == "add":
            if self.fail_on_add is not None:
                raise self.fail_on_add
            document = _Document(self._bookmarks)
            document.template = to_text(args[0]) if args else ""
            document._children["tables"].fail_on_add = self._fail_tables_add
            self.added.append(document)
            return document
        return super()._method(key, args, named)


class MockWordApplication(_Mock):
    """The Word.Application the macro creates, recording its lifecycle."""

    vba_type_name = "Application"

    def __init__(
        self,
        bookmarks: set[str] | None = None,
        fail_tables_add: Exception | None = None,
        screen_updating: bool = True,
    ) -> None:
        super().__init__()
        self._children["documents"] = _Documents(
            bookmarks if bookmarks is not None else {"Num", "Customer", "Object", "HeaderNum", "Spec_Table", "Subject"},
            fail_tables_add=fail_tables_add,
        )
        # Word starts with screen updating on. The macro reads this before freezing
        # it, so the prior value must be a real bool, not a missing property.
        self._props["screenupdating"] = screen_updating
        self.screen_history: list[object] = []
        self.quit_calls = 0
        self.quit_args: list[object] = []

    def vba_set(self, name, value, args=(), named=None, by_ref=False):
        if name.lower() == "screenupdating":
            self.screen_history.append(value)
        super().vba_set(name, value, args, named, by_ref=by_ref)

    def _method(self, key, args, named):
        if key == "quit":
            self.quit_calls += 1
            self.quit_args.append(args[0] if args else NOTHING)
            return NOTHING
        return super()._method(key, args, named)

    @property
    def documents(self) -> _Documents:
        return self._children["documents"]  # type: ignore[return-value]

    @property
    def document(self) -> _Document:
        return self.documents.added[-1]


ALL_BOOKMARKS = {"Num", "Customer", "Object", "HeaderNum", "Spec_Table", "Subject"}


def install_word_mock(app, word: MockWordApplication, attached_word: MockWordApplication | None = None) -> None:
    """Wire a mock Word into a pyOpenVBA Excel interpreter.

    Supplies the real-world members the headless interpreter leaves
    unimplemented (``Dir$`` reads the actual filesystem, ``GetObject`` reports no
    running Word unless ``attached_word`` is given, ``Application.PathSeparator``
    is the host separator), and routes ``CreateObject("Word.Application")`` to
    ``word``. The intrinsic registry is copied first so the shared global table is
    never mutated. Passing ``attached_word`` simulates an already-running Word
    instance that the macro must not quit on failure.
    """
    interpreter = app.interpreter
    interpreter._intrinsics = dict(interpreter._intrinsics)

    def fake_dir(_interp, args, named):
        path = Path(to_text(args[0]))
        return path.name if path.is_file() else ""

    interpreter._intrinsics["dir"] = fake_dir
    interpreter._intrinsics["getobject"] = lambda _i, _a, _n: attached_word if attached_word is not None else NOTHING

    original_get = app.application.vba_get

    def patched_get(name, args=(), named=None):
        if name.lower() == "pathseparator":
            return os.sep
        return original_get(name, args, named)

    app.application.vba_get = patched_get
    interpreter.host.create = lambda name: word if name.lower() == "word.application" else UNRESOLVED
