"""The normalised import model every reader fills in.

Nothing here knows about PowerPoint or Streamlit: a reader turns one uploaded
file into ``Table`` objects, and ``ImportResult`` merges them in upload order.
"""

from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd

KINDS = ("cafe", "movies", "vas", "languages")


@dataclass
class Table:
    """One table read from a file, plus where it came from."""

    name: str
    frame: pd.DataFrame
    source: str = ""
    variants: list = field(default_factory=list)

    @property
    def rows(self) -> int:
        return 0 if self.frame is None else int(len(self.frame))


def _file_of(table: Table) -> str:
    """The upload a table came from: 'cafe.xlsx · Cafe' -> 'cafe.xlsx'."""
    return str(table.source).split(" · ", 1)[0]


@dataclass
class FileRead:
    """Everything one uploaded file yielded."""

    name: str
    fmt: str = "unknown"
    tables: list = field(default_factory=list)
    figures: list = field(default_factory=list)
    text: str | None = None
    warnings: list = field(default_factory=list)
    ok: bool = True

    @property
    def recognised(self) -> bool:
        return bool(self.tables or self.figures or (self.text and self.text.strip()))

    def summary(self) -> dict:
        return {
            "name": self.name,
            "fmt": self.fmt,
            "ok": self.ok,
            "tables": [(table.name, table.rows) for table in self.tables],
            "figures": len(self.figures),
            "recognised": self.recognised,
            "warnings": list(self.warnings),
        }


@dataclass
class FieldValues:
    """KPI figures with a source per field; the later upload wins per field."""

    values: dict = field(default_factory=dict)
    sources: dict = field(default_factory=dict)

    def set(self, key: str, value, source: str) -> None:
        self.values[key] = float(value)
        self.sources[key] = source

    def update_from(self, figures, source: str) -> int:
        """figures: [(metric_key, value)] - returns how many fields were set."""
        filled = 0
        for key, value in figures:
            if key:
                self.set(key, value, source)
                filled += 1
        return filled


@dataclass
class ImportResult:
    """What a batch of uploads produced, merged in upload order."""

    files: list = field(default_factory=list)
    kpis: list = field(default_factory=list)
    series: dict = field(default_factory=dict)
    provenance: dict = field(default_factory=dict)
    figures: FieldValues = field(default_factory=FieldValues)
    figure_rows: list = field(default_factory=list)
    texts: list = field(default_factory=list)
    unrecognised: list = field(default_factory=list)
    warnings: list = field(default_factory=list)

    def keep(self, kind: str, table: Table) -> None:
        """Merge one classified table.

        A later upload wins outright. Within one file the richest table wins:
        a thinner sheet of the same kind never replaces a fuller one.
        """
        if table.frame is None or table.frame.empty:
            self.warnings.append(f"{table.source}: no rows after cleaning.")
            return
        previous = self.series.get(kind)
        if (
            previous is not None
            and not previous.frame.empty
            and _file_of(table) == _file_of(previous)
            and table.rows <= previous.rows
        ):
            self.warnings.append(
                f"{table.source}: also looks like {kind} data, but "
                f"'{previous.source}' has more rows - keeping that one."
            )
            return
        self.series[kind] = table
        self.provenance[kind] = table.source

    def field_sources(self) -> list:
        return [
            {"Metric": key, "Value": value, "Source": self.figures.sources.get(key, "")}
            for key, value in self.figures.values.items()
        ]
