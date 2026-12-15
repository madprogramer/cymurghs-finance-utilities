from __future__ import annotations

from dataclasses import dataclass
from enum import IntEnum


class Severity(IntEnum):
    INFO = 0
    WARNING = 1
    ERROR = 2  # blocks export


@dataclass(frozen=True)
class Issue:
    severity: Severity
    code: str
    message: str
    file: str = ""
    sheet: str = ""
    cell: str = ""
    row: int | None = None

    @property
    def location(self) -> str:
        if self.cell:
            return self.cell
        if self.row:
            return f"row {self.row}"
        return ""
