"""Рамки только над видимыми редактируемыми ячейками Treeview (Tk 8.6)."""

from __future__ import annotations

import tkinter as tk
from collections.abc import Callable
from tkinter import ttk


class CellFields:
    def __init__(
        self, tree: ttk.Treeview, column: str, is_editable: Callable[[str], bool], on_click: Callable[[str], None],
    ) -> None:
        self.tree = tree
        self.column = column
        self.is_editable = is_editable
        self.on_click = on_click
        self.fields: list[tk.Label] = []
        self._items: dict[tk.Label, str] = {}
        self._pending: str | None = None
        for event in ("<Configure>", "<Map>", "<B1-Motion>", "<ButtonRelease-1>"):
            tree.bind(event, self.refresh, add="+")
        tree.bind("<Destroy>", self._destroy, add="+")

    def refresh(self, _event=None) -> None:
        if self._pending is None:
            self._pending = self.tree.after_idle(self._draw)

    def _destroy(self, _event) -> None:
        if self._pending is not None:
            self.tree.after_cancel(self._pending)
            self._pending = None

    def _visible_cells(self):
        tree = self.tree
        if not tree.winfo_ismapped():
            return
        width, height = tree.winfo_width(), tree.winfo_height()
        # После прокрутки Tk может вернуть предыдущую строку для координаты в заголовке.
        for y in range(height):
            item = tree.identify_row(y)
            if item and (box := tree.bbox(item, self.column)) and box[1] <= y < box[1] + box[3]:
                break
        else:
            return
        while item and (box := tree.bbox(item, self.column)):
            x, y, w, h = box
            if y >= height or x >= width or x + w <= 0:
                break
            left, right = max(1, x + 2), min(width - 1, x + w - 2)
            top, bottom = max(1, y + 2), min(height - 1, y + h - 2)
            if self.is_editable(item) and right > left and bottom > top:
                yield item, (left, top, right - left, bottom - top)
            item = tree.next(item)

    def _draw(self) -> None:
        self._pending = None
        self._items.clear()
        for index, (item, (x, y, width, height)) in enumerate(self._visible_cells()):
            field = self.fields[index] if index < len(self.fields) else self._new_field()
            self._items[field] = item
            field.configure(text=self.tree.set(item, self.column))
            field.place(x=x, y=y, width=width, height=height, bordermode="outside")
        for field in self.fields[len(self._items):]:
            field.place_forget()

    def _new_field(self) -> tk.Label:
        field = tk.Label(
            self.tree, anchor="e", padx=4, borderwidth=0, highlightthickness=1,
            highlightbackground="#98b4d0", background="white", foreground="#16304c", cursor="xterm", takefocus=False,
        )
        field.lower()  # Рамки находятся под открытым редактором и списком групп.
        field.bind("<ButtonPress-1>", self._click)
        field.bind("<MouseWheel>", lambda event: self._wheel("<MouseWheel>", event, delta=event.delta))
        for button in (4, 5):
            sequence = f"<Button-{button}>"
            field.bind(sequence, lambda event, seq=sequence: self._wheel(seq, event))
        self.fields.append(field)
        return field

    def _click(self, event) -> str:
        if item := self._items.get(event.widget):
            self.on_click(item)
        return "break"

    def _wheel(self, sequence: str, event, **options) -> str:
        self.tree.event_generate(sequence, state=event.state, **options)
        return "break"
